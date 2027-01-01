import unittest
import tempfile
from pathlib import Path
from main import build
from pptx import Presentation
class TestDeck(unittest.TestCase):
    def test_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"test.pptx"
            self.assertEqual(build({"title":"Demo","sections":[{"title":"Scope","points":["A","B"]}]},p),2)
            self.assertEqual(len(Presentation(p).slides),2)
            with self.assertRaises(FileExistsError):
                build({"title":"Demo","sections":[{"title":"Scope","points":["A"]}]},p)
    def test_invalid(self):
        with self.assertRaises(ValueError): build({"title":"Demo","sections":[]}, "unused")
    def test_notes(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "notes.pptx"
            build({"title":"Demo","sections":[{"title":"Scope","points":["A"],"notes":"Speaker note"}]},p)
            self.assertEqual(Presentation(p).slides[1].notes_slide.notes_text_frame.text,"Speaker note")
if __name__=="__main__": unittest.main()
