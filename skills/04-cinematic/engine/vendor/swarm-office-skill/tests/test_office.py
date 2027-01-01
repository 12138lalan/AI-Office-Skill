"""Run with python -m unittest discover -s tests -v."""

import json
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from PIL import ImageChops
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from plan import read_brief, compile_brief, W, H
from motion import plan_motion, frame
from run import main


class OfficeTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.out = Path(tmp.name) / "project"
        self.path = Path(tmp.name) / "source.json"
        self.demo = ROOT / "examples/wind.json"
        self.brief = read_brief(self.demo)

    def test_office_round_trip(self):
        main([str(self.demo), "-o", str(self.out), "--no-video"])
        deck = Presentation(self.out / "slides.pptx")
        self.assertEqual(len(deck.slides), 3)
        page = deck.slides[1]
        shapes = {s.name: s for s in page.shapes}
        self.assertEqual(shapes["title"].text, self.brief["slides"][0]["title"])
        self.assertEqual(shapes["value-5"].text, "128")
        self.assertGreater(shapes["bar-5"].height, shapes["bar-0"].height)
        report = Document(self.out / "report.docx")
        self.assertEqual(report.tables[0].cell(6, 1).text, "128")
        sheet = load_workbook(self.out / "data.xlsx").active
        self.assertEqual(sum(c.value for c in sheet["B"][1:]), 613)
        self.assertEqual(len(sheet._charts), 1)
        self.assertFalse((self.out / "swarm.mp4").exists())

    def test_no_overwrite(self):
        self.out.mkdir()
        sentinel = self.out / "slides.pptx"
        sentinel.write_bytes(b"keep")
        with self.assertRaises(SystemExit):
            main([str(self.demo), "-o", str(self.out), "--no-video"])
        self.assertEqual(sentinel.read_bytes(), b"keep")

    def test_markdown_and_empty_chart_book(self):
        main([str(ROOT / "examples/brief.md"), "-o", str(self.out), "--theme", "ember", "--no-video"])
        self.assertFalse((self.out / "data.xlsx").exists())
        self.assertEqual(len(Presentation(self.out / "slides.pptx").slides), 3)
        self.assertEqual(Document(self.out / "report.docx").paragraphs[0].text, "城市骑行周")

    def test_invalid_series(self):
        for values in ([1], [-1, 2], [float("nan"), 1], [True, 2], ["one", 2]):
            self.brief["slides"][0]["chart"].update(labels=["a", "b"], values=values)
            self.path.write_text(json.dumps(self.brief), encoding="utf8")
            with self.assertRaises(ValueError):
                read_brief(self.path)

    def test_choreography_and_seek(self):
        model = compile_brief(self.brief)
        for count in (4, 8, 28):
            for i, s in enumerate(plan_motion(model, count, 5, 12)):
                self.assertEqual(len(s["workers"]), count)
                self.assertTrue(s["relay"])
                self.assertEqual(len(s["jobs"]), len(model["deck"]["slides"][i]["elements"]))
                for j in s["jobs"]:
                    self.assertTrue(0 <= j["worker"] < count)
                    self.assertTrue(0 <= j["at"] < j["end"] < s["frames"])
                for cue in s["relay"]:
                    self.assertLess(cue["media"], cue["controls"])
                    self.assertLess(cue["controls"], cue["timeline"])
                a = frame(model, i, s, 21)
                b = frame(model, i, s, 59)
                self.assertIsNotNone(ImageChops.difference(a, b).getbbox())
                self.assertIsNone(ImageChops.difference(a, frame(model, i, s, 21)).getbbox())
                self.assertEqual(b.size, (W, H))
                for el in model["deck"]["slides"][i]["elements"]:
                    x, y, w, h = el["rect"]
                    self.assertTrue(min(x, y) >= 0 and x + w <= W and y + h <= H)

    def test_short_movie_and_literal_input(self):
        import imageio_ffmpeg

        self.brief["slides"] = self.brief["slides"][:1]
        self.brief["slides"][0]["title"] = "<script>demo</script>"
        self.brief["slides"][0]["chart"]["labels"][0] = "=3+7"
        self.path.write_text(json.dumps(self.brief), encoding="utf8")
        main([str(self.path), "-o", str(self.out), "--fps", "12", "--width", "960", "--seconds", "3"])
        movie = self.out / "swarm.mp4"
        self.assertEqual(imageio_ffmpeg.count_frames_and_secs(str(movie))[0], 72)
        page = (self.out / "replay.html").read_text(encoding="utf8")
        self.assertIn("&lt;script&gt;demo", page)
        self.assertIn("data:video/mp4;base64,", page)
        self.assertNotIn("<script>demo", page)
        cell = load_workbook(self.out / "data.xlsx").active["A2"]
        self.assertEqual((cell.value, cell.data_type), ("=3+7", "s"))


if __name__ == "__main__":
    unittest.main()
