# /// script
# requires-python = ">=3.11"
# dependencies = ["python-pptx==1.0.2", "pymupdf>=1.26,<2", "filelock>=3.13,<4"]
# ///
"""Collect speaker decks and publish one verified presentation per forum and half-day."""

import argparse
import http.client
import json
import os
import re
import shutil
import tempfile
from contextlib import contextmanager
from datetime import time
from pathlib import Path
from urllib.parse import urlsplit
from urllib.request import Request, urlopen
from zipfile import BadZipFile
from zoneinfo import ZoneInfo

from filelock import FileLock, Timeout
from lxml.etree import XMLSyntaxError
from playback import file_sha256, publish_room, receipt_matches
from pptx.exc import PackageNotFoundError
from schedule import (
    ENDING,
    LUNCH,
    OPENING,
    groups,
    interlude_names,
    read_schedule,
    safe_name,
    sessionize_rows,
    spans_multiple_days,
)

SCHEDULE = Path("sessions.json")
CACHE = Path(".sessionize-slides")
CONFIG = CACHE / "config.json"
ERRORS = (
    OSError,
    ValueError,
    KeyError,
    TypeError,
    RuntimeError,
    http.client.HTTPException,
    BadZipFile,
    XMLSyntaxError,
    PackageNotFoundError,
)


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


@contextmanager
def atomic_output(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
        temp = Path(stream.name)
    try:
        yield temp
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def write_json(path, data):
    with atomic_output(path) as temp:
        temp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def request(url):
    if urlsplit(url).scheme not in ("https", "http"):
        raise ValueError("Expected an HTTP(S) address")
    return urlopen(Request(url, headers={"User-Agent": "sessionize-slides-merge/1"}), timeout=60)


def configure(args):
    api = args.api
    if urlsplit(api).scheme != "https" or urlsplit(api).netloc != "sessionize.com":
        raise ValueError("Expected a Sessionize HTTPS API URL")
    write_json(CONFIG, {"sessionize_api": api})
    print(f"[config] Sessionize API saved → {CONFIG}")


def fetch(args):
    api = args.api
    if api is None and CONFIG.exists():
        api = read_json(CONFIG).get("sessionize_api")
    if not api:
        raise ValueError("Provide the Sessionize Sessions API URL with --api")
    with request(api) as stream:
        rows = list(sessionize_rows(json.load(stream), args.question))
    sessions = read_schedule(rows, args.timezone)
    for row, session in zip(rows, sessions):
        row.update(start=session.start.isoformat(), end=session.end.isoformat())
    write_json(SCHEDULE, rows)
    write_json(CONFIG, {"sessionize_api": api})
    print(f"[schedule] {len(rows)} entries → {SCHEDULE}")
    print(f"[config] Sessionize API saved → {CONFIG}")
    for room in sorted({row["room"] for row in rows if row["kind"] == "talk"}):
        talks = [row for row in rows if row["kind"] == "talk" and row["room"] == room]
        submitted = sum(bool(row["source"]) for row in talks)
        print(f"[schedule] {room}: {len(talks)} talks, {submitted} with slide links")


def download_records():
    path = CACHE / "downloads.json"
    if path.exists():
        return read_json(path)
    legacy = Path(".downloads.json")
    if legacy.exists():
        return {name: record for name, record in read_json(legacy)["files"].items() if record.get("url")}
    return {}


def cached_path(item, records, dated):
    """Check the current layout first, then the alternate layout for this session."""
    for path in (item.download_path(dated), item.download_path(not dated)):
        record = records.get(str(path), {})
        if record.get("url") == item.source and path.is_file() and file_sha256(path) == record["sha256"]:
            return path
    return None


def retrieve(item, records, dated):
    dest = item.download_path(dated)
    existing = cached_path(item, records, dated)
    if existing == dest:
        print(f"[unchanged] {existing} (cached)")
        return existing
    previous = records.get(str(dest))
    with atomic_output(dest) as temp:
        if existing is not None:
            shutil.copyfile(existing, temp)
            digest = file_sha256(temp)
            if digest != records[str(existing)]["sha256"]:
                raise OSError(f"Cached file changed while copying: {existing}")
        else:
            with request(item.source) as response, temp.open("wb") as file:
                shutil.copyfileobj(response, file)
                length = response.headers.get("Content-Length")
            if not temp.stat().st_size or (length and temp.stat().st_size != int(length)):
                raise OSError(f"Incomplete download: {dest}")
            digest = file_sha256(temp)
    status = "new" if previous is None else "unchanged" if previous["sha256"] == digest else "updated"
    records[str(dest)] = {"url": item.source, "sha256": digest}
    write_json(CACHE / "downloads.json", records)
    print(f"[{status}] {dest}")
    return dest


def clean_placeholders(skipped, expected):
    root = Path(".")
    candidates = list(root.glob("*/*-【缺PPT】*.txt"))
    candidates.extend(
        path
        for pattern in ("*/*-*.txt", "*/????-??-??/*-*.txt")
        for path in root.glob(pattern)
        if re.fullmatch(r"\d{4}-\[MISSING-SLIDES\] .+\.txt", path.name)
    )
    for path in candidates:
        if path.parts[0] in skipped or path in expected or path.is_symlink() or not path.is_file():
            continue
        with path.open("rb") as stream:
            signature = stream.readline(100).rstrip()
        if signature in (b"Slides not submitted", "讲者尚未提交 PPT".encode()):
            path.unlink()
            print(f"[removed placeholder] {path}")


def download(args):
    records = download_records()
    expected = set()
    failures = []
    skipped = {safe_name(room) for room in args.skip_room}
    sessions = read_schedule(read_json(SCHEDULE), args.timezone)
    dated = spans_multiple_days(sessions)
    for item in sessions:
        if item.kind != "talk" or item.room in args.skip_room:
            continue
        try:
            if not item.source:
                path = item.placeholder(dated)
                content = f"Slides not submitted\n{item.room} | {item.start} | {item.title}\n"
                if not path.exists():
                    with atomic_output(path) as temp:
                        temp.write_text(content, encoding="utf-8")
                expected.add(path)
                print(f"[missing slides] {path}")
            elif item.remote:
                expected.add(retrieve(item, records, dated))
            else:
                path = Path(item.source)
                if not path.is_file():
                    raise FileNotFoundError(path)
                expected.add(path)
        except ERRORS as error:
            failures.append(f"{item.title}: {error}")
    clean_placeholders(skipped, expected)
    for name in sorted(records):
        path = Path(name)
        if path.parts and path.parts[0] not in skipped and path not in expected and path.is_file():
            print(f"[previous download] {path}")
    if failures:
        raise ValueError("\n".join(failures))


def interlude(room, aliases):
    stems = {safe_name(name).casefold() for name in aliases}
    for folder in (Path(safe_name(room)), Path(".")):
        if not folder.is_dir():
            continue
        matches = []
        for path in folder.iterdir():
            if (
                path.name.casefold() not in stems and path.stem.casefold() not in stems
            ) or not path.is_file():
                continue
            if path.stat().st_size == 0 or path.suffix.casefold() == ".pptx":
                matches.append(path)
        if len(matches) > 1:
            raise ValueError(f"Conflicting interludes: {', '.join(map(str, sorted(matches)))}")
        if matches:
            path = matches[0]
            if path.stat().st_size:
                print(f"[interlude] {aliases[0]} ← {path}")
                return path
            print(f"[suppressed] {path}")
            return None
    return None


def plan(room, period, entries, records, dated):
    inputs, interludes = [], set()

    def add_interlude(aliases, label):
        path = interlude(room, aliases)
        if path:
            inputs.append((label, path))
            interludes.add(label)

    add_interlude(OPENING, "Opening")
    tail = LUNCH if period == "AM" else ENDING
    for index, item in enumerate(entries):
        label = f"{item.start:%H:%M} {item.title}"
        if item.kind == "service":
            aliases = interlude_names(item.title)
            if (index == 0 and aliases == OPENING) or (index == len(entries) - 1 and aliases == tail):
                continue
            add_interlude(aliases, label)
        elif item.source:
            path = cached_path(item, records, dated) if item.remote else Path(item.source)
            if path is None:
                raise ValueError(f"{label}: run download for {item.download_path(dated)}")
            inputs.append((label, path))
        else:
            print(f"[missing slides] {room} | {label}")
    add_interlude(tail, tail[0])
    return inputs, interludes


def merge(args):
    records = download_records()
    failures = []
    sessions = read_schedule(read_json(SCHEDULE), args.timezone)
    dated = spans_multiple_days(sessions)
    scheduled = set()
    for day, room, period, entries in groups(sessions, args.split_at):
        name = Path(f"{safe_name(room)}-{period}.pptx")
        if dated:
            name = Path(day.isoformat()) / name
        scheduled.add(name)
        if room in args.skip_room:
            continue
        output = Path("merged") / name
        receipt = CACHE / "verified" / name.with_suffix(".json")
        try:
            inputs, interludes = plan(room, period, entries, records, dated)
            if any(path.resolve() == output.resolve() for _, path in inputs):
                raise ValueError(f"An input refers to its own output: {output}")
            hashes = {str(path): file_sha256(path) for path in {path for _, path in inputs}}
            fingerprint = [[label, str(path), hashes[str(path)]] for label, path in inputs]
            if not args.all and receipt.exists() and receipt_matches(read_json(receipt), fingerprint, output):
                print(f"[unchanged] {output}")
                continue
            verified = publish_room(inputs, output, hashes, interludes)
            write_json(receipt, verified)
        except ERRORS as error:
            failures.append(f"{name}: {error}")
    verified_dir = CACHE / "verified"
    skipped = {safe_name(room) for room in args.skip_room}
    for receipt in sorted(verified_dir.rglob("*.json")):
        name = receipt.relative_to(verified_dir).with_suffix(".pptx")
        output = Path("merged") / name
        if name not in scheduled and name.stem.rsplit("-", 1)[0] not in skipped and output.is_file():
            print(f"[no longer scheduled] {output}")
    if failures:
        raise ValueError("\n".join(failures))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--workspace", type=Path, default=Path.cwd(), help="event directory (default: current directory)"
    )
    parser.add_argument(
        "--timezone", type=ZoneInfo, help="convert offset-aware timestamps to this event timezone"
    )
    commands = parser.add_subparsers(required=True)
    setup = commands.add_parser("configure", help="save the event's Sessionize API URL")
    setup.add_argument("--api", required=True, help="Sessionize Sessions API URL")
    setup.set_defaults(run=configure)
    sync = commands.add_parser("fetch", help="write sessions.json from the Sessionize Sessions endpoint")
    sync.add_argument("--api", help="Sessionize Sessions API URL, saved for later fetches")
    sync.add_argument("--question", help="slide upload question ID or exact question text")
    sync.set_defaults(run=fetch)
    collect = commands.add_parser("download", help="cache submitted decks and maintain missing-slide markers")
    collect.set_defaults(run=download)
    build = commands.add_parser("merge", help="publish changed forum presentations")
    build.add_argument("--split-at", type=time.fromisoformat, default=time(12), metavar="HH:MM")
    build.add_argument("--all", action="store_true", help="rebuild even if the receipt matches")
    build.set_defaults(run=merge)
    for command in (collect, build):
        command.add_argument("--skip-room", action="append", default=[], metavar="FORUM")
    args = parser.parse_args()
    try:
        os.chdir(args.workspace)
        CACHE.mkdir(exist_ok=True)
        with FileLock(CACHE / "workspace.lock", timeout=0):
            args.run(args)
    except Timeout:
        parser.exit(1, "Another slide operation is running in this workspace.\n")
    except ERRORS as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()
