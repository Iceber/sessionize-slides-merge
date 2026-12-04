import functools
import json
import shutil
import subprocess
import sys
import tempfile
import threading
import unittest
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "skills/sessionize-slides-merge/scripts/sessionize_slides.py"
EXAMPLE = ROOT / "examples/two-forum-event"


class QuietHandler(SimpleHTTPRequestHandler):
    def log_message(self, *args):
        pass


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.event = Path(folder.name) / "event"
        shutil.copytree(EXAMPLE, self.event)
        self.schedule = self.event / "sessions.json"
        self.output = self.event / "merged/2026-05-20"

    def cli(self, *args, ok=True):
        result = subprocess.run(
            [sys.executable, str(SCRIPT), "--workspace", str(self.event), *args],
            text=True,
            capture_output=True,
            check=False,
        )
        self.assertEqual(result.returncode, 0 if ok else 1, result.stdout + result.stderr)
        return result.stdout + result.stderr

    def sections(self, filename):
        with ZipFile(self.output / filename) as archive:
            root = etree.fromstring(archive.read("ppt/presentation.xml"))
        return root.xpath('//*[local-name()="section"]/@name')

    def test_example_sections_incremental_and_publication_failure(self):
        self.cli("download")
        marker = self.event / "Forum A/2026-05-20/1000-[MISSING-SLIDES] Panel.txt"
        self.assertTrue(marker.is_file())
        self.cli("merge")
        self.assertEqual(self.sections("Forum A-AM.pptx"), ["Opening", "09:00 Welcome", "Lunch"])
        self.assertEqual(self.sections("Forum A-PM.pptx"), ["Opening", "13:30 Workshop", "结束"])
        self.assertEqual(
            self.sections("Forum B-PM.pptx"),
            ["Opening", "13:30 Workshop", "14:00 Coffee Break", "15:00 Coffee Break", "结束"],
        )
        self.assertEqual(self.cli("merge").count("[unchanged]"), 4)
        (self.event / "Forum A/Coffee Break.skip").unlink()
        self.assertEqual(self.cli("merge").count("[unchanged]"), 3)
        self.assertEqual(self.sections("Forum A-PM.pptx"), self.sections("Forum B-PM.pptx"))
        previous = (self.output / "Forum A-AM.pptx").read_bytes()
        (self.event / "Forum A/首页.pptx").write_bytes(b"broken")
        self.cli("merge", ok=False)
        self.assertEqual((self.output / "Forum A-AM.pptx").read_bytes(), previous)

    def test_aliases_empty_files_and_conflicts(self):
        (self.event / "Forum A/LUNCH").touch()
        (self.event / "Forum A/结束.pptx").touch()
        (self.event / "Forum A/Opening.skip").touch()
        self.assertIn("Conflicting interludes", self.cli("merge", ok=False))
        (self.event / "Forum A/首页.pptx").unlink()
        self.cli("merge", "--skip-room", "Forum B")
        self.assertEqual(self.sections("Forum A-AM.pptx"), ["09:00 Welcome"])
        self.assertEqual(self.sections("Forum A-PM.pptx"), ["13:30 Workshop"])

    def test_legacy_markers_and_explicit_period(self):
        self.output = self.event / "merged"
        self.schedule.write_text(
            json.dumps(
                [{"会场": "Hall", "时间": "2026-05-20 12:15-12:45", "议题名称": "Talk", "PPT下载链接": None}]
            )
        )
        room = self.event / "Hall"
        room.mkdir()
        legacy = room / "1215-【缺PPT】Talk.txt"
        legacy.write_text("讲者尚未提交 PPT\n会场：Hall\n")
        user_file = room / "1215-【缺PPT】Keep.txt"
        user_file.write_text("personal notes")
        self.cli("download")
        self.assertFalse(legacy.exists())
        self.assertTrue(user_file.is_file())
        marker = room / "1215-[MISSING-SLIDES] Talk.txt"
        self.assertTrue(marker.is_file())
        row = {
            "room": "Hall",
            "title": "Talk",
            "start": "2026-05-20T12:15",
            "end": "2026-05-20T12:45",
            "period": "AM",
            "source": "materials/Welcome.pptx",
        }
        self.schedule.write_text(json.dumps([row]))
        self.cli("download")
        self.assertFalse(marker.exists())
        self.cli("merge")
        self.assertIn("12:15 Talk", self.sections("Hall-AM.pptx"))
        self.assertFalse((self.output / "Hall-PM.pptx").exists())
        self.schedule.write_text("[]")
        self.assertIn("[no longer scheduled]", self.cli("merge"))
        self.assertTrue((self.output / "Hall-AM.pptx").is_file())

    def test_fetch_download_cache_and_retry(self):
        self.output = self.event / "merged"
        upstream = self.event.parent / "upstream"
        upstream.mkdir()
        server = ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(QuietHandler, directory=upstream))
        self.addCleanup(server.server_close)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        self.addCleanup(server.shutdown)
        url = f"http://127.0.0.1:{server.server_port}"
        attachment = upstream / "talk.pptx"
        shutil.copyfile(self.event / "materials/Welcome.pptx", attachment)
        talk = {
            "id": "s1",
            "title": "Talk",
            "room": "Hall",
            "startsAt": "2026-05-20T01:00Z",
            "endsAt": "2026-05-20T01:30Z",
            "isServiceSession": False,
            "questionAnswers": [
                {"questionType": "File_upload", "id": "slides", "answer": url + "/talk.pptx"},
                {"questionType": "File_upload", "id": "bio", "answer": url + "/bio.pdf"},
            ],
        }
        service = dict(
            talk,
            id="s2",
            title="Coffee Break",
            startsAt="2026-05-20T01:30Z",
            endsAt="2026-05-20T01:45Z",
            room=None,
            isServiceSession=True,
            questionAnswers=[],
        )
        (upstream / "sessions").write_text(json.dumps([{"sessions": [talk, service]}]))
        self.cli("fetch", "--api", url + "/sessions", ok=False)
        self.cli("--timezone", "Asia/Shanghai", "fetch", "--api", url + "/sessions", "--question", "slides")
        rows = json.loads(self.schedule.read_text())
        self.assertEqual(rows[1]["kind"], "service")
        self.assertEqual(rows[0]["start"], "2026-05-20T09:00:00")
        self.cli("download")
        self.cli("merge")
        self.assertIn("09:30 Coffee Break", self.sections("Hall-AM.pptx"))
        attachment.unlink()
        self.assertIn("(cached)", self.cli("download"))
        # A workspace created by the previous version can be rebuilt offline.
        flat = Path("Hall/0900-Talk.pptx")
        dated = flat.parent / "2026-05-20" / flat.name
        (self.event / dated.parent).mkdir()
        (self.event / flat).rename(self.event / dated)
        manifest = self.event / ".sessionize-slides/downloads.json"
        records = json.loads(manifest.read_text())
        records[str(dated)] = records.pop(str(flat))
        manifest.write_text(json.dumps(records))
        self.cli("merge")
        self.cli("download")
        self.assertEqual((self.event / flat).read_bytes(), (self.event / dated).read_bytes())
        self.cli("merge")
        self.assertIn("[unchanged]", self.cli("merge"))
        rows[0]["source"] = url + "/v2/talk.pptx"
        self.schedule.write_text(json.dumps(rows))
        self.cli("download", ok=False)
        self.cli("merge", ok=False)
        self.assertEqual(
            (self.event / "Hall/0900-Talk.pptx").read_bytes(),
            (self.event / "materials/Welcome.pptx").read_bytes(),
        )
        (upstream / "v2").mkdir()
        shutil.copyfile(self.event / "Opening.pptx", upstream / "v2/talk.pptx")
        self.cli("download")
        self.assertNotIn("[unchanged]", self.cli("merge"))


if __name__ == "__main__":
    unittest.main()
