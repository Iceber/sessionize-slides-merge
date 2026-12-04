"""Normalize Sessionize, local and legacy schedules into event-local sessions."""

import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit


def safe_name(value):
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", value).strip(" .")
    if not name:
        raise ValueError(f"No usable filename in {value!r}")
    return unicodedata.normalize("NFC", name)


@dataclass(frozen=True)
class Session:
    id: str
    title: str
    room: str | None
    start: datetime
    end: datetime
    kind: str
    period: str | None
    source: str | None

    @property
    def remote(self):
        return self.source and urlsplit(self.source).scheme in ("http", "https")

    def directory(self, dated):
        room = Path(safe_name(self.room))
        return room / self.start.date().isoformat() if dated else room

    @property
    def basename(self):
        return f"{self.start:%H%M}-{safe_name(self.title)}"

    def download_path(self, dated):
        suffix = Path(urlsplit(self.source).path).suffix.lower() or ".pptx"
        return self.directory(dated) / (self.basename + suffix)

    def placeholder(self, dated):
        return self.directory(dated) / f"{self.start:%H%M}-[MISSING-SLIDES] {safe_name(self.title)}.txt"


def sessionize_rows(groups, question=None):
    found_question = False
    for group in groups:
        for row in group["sessions"]:
            service = row["isServiceSession"]
            if not (row.get("startsAt") and row.get("endsAt") and (row.get("room") or service)):
                print(f"[unscheduled] {row['title']}")
                continue
            uploads = [
                qa
                for qa in row.get("questionAnswers") or []
                if qa.get("questionType") == "File_upload"
                and (question is None or question in (qa.get("question"), str(qa.get("id"))))
            ]
            found_question |= bool(uploads) and not service
            if not service and len(uploads) > 1:
                raise ValueError(f"{row['title']}: select a unique --question for the slide upload")
            yield {
                "id": str(row["id"]),
                "title": row["title"],
                "room": row.get("room"),
                "start": row["startsAt"],
                "end": row["endsAt"],
                "kind": "service" if service else "talk",
                "source": uploads[0].get("answer") if uploads and not service else None,
            }
    if question is not None and not found_question:
        raise ValueError(f"No scheduled talk contains the upload question {question!r}")


def legacy_row(row):
    day, interval = row["时间"].split()
    start, end = interval.split("-")
    return {
        "room": row["会场"],
        "start": f"{day}T{start}",
        "end": f"{day}T{end}",
        "title": row["议题名称"],
        "source": row["PPT下载链接"],
    }


def local_time(value, zone):
    stamp = datetime.fromisoformat(value)
    if stamp.tzinfo and zone:
        stamp = stamp.astimezone(zone)
    return stamp.replace(tzinfo=None)


def read_schedule(rows, zone=None):
    if not isinstance(rows, list):
        raise TypeError("Expected a JSON array of sessions")
    sessions = []
    rooms, destinations, ids = {}, set(), set()
    for row in rows:
        if "会场" in row:
            row = legacy_row(row)
        room = row.get("room")
        if not isinstance(row["title"], str):
            raise TypeError("Expected a session title")
        title = row["title"].strip()
        safe_name(title)
        kind = row.get("kind", "talk")
        if kind not in ("talk", "service") or (not room and kind == "talk"):
            raise ValueError(f"{title}: invalid kind or missing forum")
        if room:
            key = safe_name(room).casefold()
            if key == "merged" or rooms.setdefault(key, room) != room:
                raise ValueError(f"{room}: conflicting forum directory")
        start, end = (local_time(row[field], zone) for field in ("start", "end"))
        period = row.get("period")
        if end <= start or period not in (None, "AM", "PM"):
            raise ValueError(f"{title}: invalid times or period")
        ident = str(row.get("id") or f"{room}/{start.isoformat()}/{title}")
        if (room, ident) in ids:
            raise ValueError(f"Duplicate session ID {ident} in {room}")
        ids.add((room, ident))
        item = Session(ident, title, room, start, end, kind, period, row.get("source") or None)
        if kind == "talk":
            key = (item.directory(dated=True) / item.basename).as_posix().casefold()
            if key in destinations:
                raise ValueError(f"Conflicting talk filenames: {key}")
            destinations.add(key)
        sessions.append(item)
    return sessions


OPENING = ("Opening", "首页")
LUNCH = ("Lunch", "午休")
ENDING = ("结束", "Closing")


def interlude_names(title):
    for names in (OPENING, LUNCH, ENDING):
        if any(name.casefold() == title.casefold() for name in names):
            return names
    return (title,)


def half_day(item, split_at):
    return item.period or ("AM" if item.start.time() < split_at else "PM")


def spans_multiple_days(sessions):
    return len({item.start.date() for item in sessions}) > 1


def groups(sessions, split_at):
    """A roomless service applies to each active forum on the same day."""
    by_day = defaultdict(list)
    for item in sessions:
        by_day[item.start.date()].append(item)
    for day, items in sorted(by_day.items()):
        forums = sorted({item.room for item in items if item.kind == "talk"})
        for room in forums:
            periods = defaultdict(list)
            events = sorted(
                (item for item in items if item.room in (room, None)), key=lambda item: item.start
            )
            talks = [item for item in events if item.kind == "talk"]
            morning_end = max((item.end for item in talks if half_day(item, split_at) == "AM"), default=None)
            afternoon_start = min(
                (item.start for item in talks if half_day(item, split_at) == "PM"), default=None
            )
            for item in events:
                period = half_day(item, split_at)
                if (
                    item.kind == "service"
                    and not item.period
                    and interlude_names(item.title) == LUNCH
                    and (morning_end is None or morning_end <= item.start)
                    and (afternoon_start is None or item.start < afternoon_start)
                ):
                    period = "AM"
                periods[period].append(item)
            for period in ("AM", "PM"):
                entries = periods[period]
                if any(item.kind == "talk" for item in entries):
                    yield day, room, period, entries
