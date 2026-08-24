import sys
import types
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "template"))
design_stub = types.ModuleType("lib.design")
design_stub.COL = {"blue": "0000FF", "sep": "CCCCCC"}
sys.modules.setdefault("lib.design", design_stub)

from lib.shapes import _apply_text_frame


def _text_frame():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    textbox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    return textbox.text_frame


class RunLevelTextPropsTests(unittest.TestCase):
    """Paragraph-level formatting must reach each run's own rPr.

    A bare run is resolved against the placeholder/layout/master list style,
    not against its sibling defRPr, so paragraph-only formatting is dropped on
    open and then written back as an explicit rPr on the first save.
    """

    def test_paragraph_defaults_are_written_onto_each_run(self):
        tf = _text_frame()
        _apply_text_frame(
            tf,
            [{"runs": [{"text": "first "}, {"text": "second"}]}],
            font="Georgia",
            size=18,
        )

        paragraph = tf.paragraphs[0]
        self.assertEqual(len(paragraph.runs), 2)
        for run in paragraph.runs:
            rPr = run._r.find(qn("a:rPr"))
            self.assertIsNotNone(rPr, "run inherited formatting instead of carrying it")
            self.assertEqual(rPr.get("sz"), "1800")
            latin = rPr.find(qn("a:latin"))
            self.assertIsNotNone(latin)
            self.assertEqual(latin.get("typeface"), "Georgia")

        # defRPr is still emitted: it governs the end-paragraph mark and any
        # text typed into the shape later.
        defRPr = paragraph._p.find(qn("a:pPr")).find(qn("a:defRPr"))
        self.assertIsNotNone(defRPr)
        self.assertEqual(defRPr.get("sz"), "1800")

    def test_run_props_override_paragraph_defaults_without_dropping_them(self):
        tf = _text_frame()
        _apply_text_frame(
            tf,
            [{"runs": [{"text": "body "}, {"text": "caption", "size": 11}]}],
            font="Georgia",
            size=18,
        )

        body, caption = tf.paragraphs[0].runs
        self.assertEqual(body._r.find(qn("a:rPr")).get("sz"), "1800")

        caption_rPr = caption._r.find(qn("a:rPr"))
        self.assertEqual(caption_rPr.get("sz"), "1100")
        # Overriding one property must not discard the rest of the paragraph's.
        self.assertEqual(caption_rPr.find(qn("a:latin")).get("typeface"), "Georgia")

    def test_plain_text_paragraph_also_carries_the_defaults(self):
        tf = _text_frame()
        _apply_text_frame(tf, [{"text": "plain"}], font="Georgia", size=18)

        rPr = tf.paragraphs[0].runs[0]._r.find(qn("a:rPr"))
        self.assertIsNotNone(rPr)
        self.assertEqual(rPr.get("sz"), "1800")
        self.assertEqual(rPr.find(qn("a:latin")).get("typeface"), "Georgia")


if __name__ == "__main__":
    unittest.main()
