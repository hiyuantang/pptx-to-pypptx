import base64
import io
import json
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image, ImageDraw


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from build_lecture_html import build_lecture_html
from extract_lecture_assets import extract_lecture_assets
from extract_notes import generate_target_markdown
from extract_slide import extract_slide
from finalize_lecture_notes import finalize_markdown
from helpers.lecture_assets import (
    add_light_background_underlay,
    inspect_canvas_risk,
    inspect_light_background_risk,
    remove_edge_background,
    remove_large_flat_backdrop,
    trim_transparent,
)
from helpers.lecture_shapes import (
    parse_shape_ids,
    resolve_slide_shape_selection,
)
from helpers.pptx_utils import read_slide_size
from helpers.powerpoint import _normalize_powerpoint_image
from helpers.slide_xml import read_slide_shapes
from prepare_lecture_asset import prepare_asset
from validate_lecture_notes import validate_lecture_notes


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"


def _lecture_markdown(body: str = "") -> str:
    suffix = f"\n\n{body}" if body else ""
    return (
        "# Lecture\n\nOpening paragraph.\n\n"
        "## Table of Contents\n\n"
        "- [Core Concept](#core-concept)\n"
        "  - [Worked Example](#worked-example)\n\n"
        "## Core Concept\n\nConcept prose.\n\n"
        "### Worked Example\n\nExample prose."
        f"{suffix}\n"
    )


def _sized_image(filename: str, alt: str = "Concept diagram", width: str = "50%") -> str:
    return (
        f'<img src="lecture-notes-assets/{filename}" alt="{alt}" '
        f'width="{width}" />'
    )


def _visual_ledger(rows: list[tuple[str, str, str]]) -> str:
    body = "\n".join(
        f"| Core concept | 1-2 | {candidate} | {disposition} | {reason} |"
        for candidate, disposition, reason in rows
    )
    return (
        "# Visual coverage ledger\n\n"
        "| Prose section / teaching claim | Source slide(s) or build family | "
        "Candidate visual | Disposition | Reason / QA result |\n"
        "|---|---|---|---|---|\n"
        f"{body}\n"
    )


def _count_only_pptx(path: Path, slide_count: int) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        for slide in range(1, slide_count + 1):
            archive.writestr(f"ppt/slides/slide{slide}.xml", "<slide/>")


def _visual_text_pptx(path: Path, labels: list[str]) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        for slide, label in enumerate(labels, 1):
            archive.writestr(
                f"ppt/slides/slide{slide}.xml",
                f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree>'
                f"<p:sp><p:txBody><a:p><a:r><a:t>{label}</a:t></a:r></a:p>"
                "</p:txBody></p:sp></p:spTree></p:cSld></p:sld>",
            )


def _source_notes(slide_count: int, narrative_words: int) -> str:
    markers = "\n".join(
        f"<!-- lecture-source-slide: {slide} -->\n"
        f"## Slide {slide}: Topic\n"
        for slide in range(1, slide_count + 1)
    )
    narrative = " ".join(
        ["concept", "prose"] + ["source"] * max(0, narrative_words - 2)
    )
    return f"# Speaker Notes: Lecture\n\n{markers}\n{narrative}\n"


def _content_ledger(slide_count: int, *, covered: str | None = None) -> str:
    covered = covered or f"1-{slide_count}"
    anchor_slide = covered.rsplit("-", 1)[-1]
    return (
        "# Content coverage ledger\n\n"
        "| Source slide(s) | Teaching unit | Source details | Destination in notes | "
        "Disposition | Reason |\n"
        "|---|---|---|---|---|---|\n"
        f"| {covered} | Core material | {anchor_slide}: concept prose | Core Concept | "
        "`retain` | Retained completely. |\n"
    )


def _slide_xml(title: str) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:pic>
      <p:nvPicPr>
        <p:cNvPr id="3" name="Picture 3" descr="Transparent Diagram.png"/>
        <p:cNvPicPr/><p:nvPr/>
      </p:nvPicPr>
      <p:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr>
        <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </p:spPr>
    </p:pic>
    <p:graphicFrame>
      <p:nvGraphicFramePr>
        <p:cNvPr id="7" name="Token Table"/>
        <p:cNvGraphicFramePr/><p:nvPr/>
      </p:nvGraphicFramePr>
      <p:xfrm><a:off x="914400" y="2743200"/><a:ext cx="1828800" cy="457200"/></p:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
          <a:tbl>
            <a:tblPr/><a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
            <a:tr h="457200"><a:tc>
              <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>token</a:t></a:r></a:p></a:txBody>
              <a:tcPr/>
            </a:tc></a:tr>
          </a:tbl>
        </a:graphicData>
      </a:graphic>
    </p:graphicFrame>
    <p:grpSp>
      <p:nvGrpSpPr><p:cNvPr id="4" name="Diagram Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm>
        <a:off x="3657600" y="1828800"/><a:ext cx="1828800" cy="914400"/>
        <a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="914400"/>
      </a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Diagram Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="6" name="Unselected Callout"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>
      </p:sp>
    </p:grpSp>
  </p:spTree></p:cSld>
</p:sld>'''


def _raw_shape_slide_xml() -> str:
    raw_shape = f'''
    <p:sp>
      <p:nvSpPr><p:cNvPr id="8" name="Raw Custom Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="1828800" y="3657600"/><a:ext cx="914400" cy="457200"/></a:xfrm>
        <a:custGeom/>
      </p:spPr>
    </p:sp>'''
    return _slide_xml("Raw Shape").replace("  </p:spTree>", f"{raw_shape}\n  </p:spTree>")


def _slide_rels(include_notes: bool) -> str:
    notes = (
        f'<Relationship Id="rIdNotes" Type="{R}/notesSlide" '
        'Target="../notesSlides/notesSlide1.xml"/>'
        if include_notes else ""
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG_R}">
  <Relationship Id="rIdImage" Type="{R}/image" Target="../media/image1.png"/>
  {notes}
</Relationships>'''


def _notes_xml() -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="{P}" xmlns:a="{A}">
  <p:cSld><p:spTree>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
      <p:spPr/>
      <p:txBody><a:bodyPr/><a:lstStyle/>
        <a:p><a:r><a:t>First paragraph.</a:t></a:r></a:p>
        <a:p><a:r><a:t>Second paragraph.</a:t></a:r></a:p>
      </p:txBody>
    </p:sp>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="3" name="Slide Number"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>
      <p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:notes>'''


def _transparent_png() -> bytes:
    image = Image.new("RGBA", (8, 6), (20, 40, 60, 255))
    image.putpixel((0, 0), (0, 0, 0, 0))
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def make_fixture_pptx(path: Path) -> None:
    presentation = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="{P}" xmlns:r="{R}">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rIdSlide1"/>
    <p:sldId id="257" r:id="rIdSlide2"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>'''
    presentation_rels = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG_R}">
  <Relationship Id="rIdSlide1" Type="{R}/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rIdSlide2" Type="{R}/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rIdTheme" Type="{R}/theme" Target="theme/theme1.xml"/>
</Relationships>'''
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("ppt/presentation.xml", presentation)
        archive.writestr("ppt/_rels/presentation.xml.rels", presentation_rels)
        archive.writestr("ppt/slides/slide1.xml", _slide_xml("First Topic"))
        archive.writestr("ppt/slides/slide2.xml", _slide_xml("Second Topic"))
        archive.writestr("ppt/slides/_rels/slide1.xml.rels", _slide_rels(include_notes=True))
        archive.writestr("ppt/slides/_rels/slide2.xml.rels", _slide_rels(include_notes=False))
        archive.writestr("ppt/notesSlides/notesSlide1.xml", _notes_xml())
        archive.writestr("ppt/media/image1.png", _transparent_png())


class LectureNotesToolTests(unittest.TestCase):
    def test_lecture_note_workflow_never_autosyncs_or_rebuilds_source(self):
        skill = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        reference = (ROOT / "references" / "LECTURE_NOTES.md").read_text(
            encoding="utf-8"
        )

        self.assertIn("Lecture-note work is read-only", skill)
        self.assertIn("Do not run `autosync.py`", reference)
        self.assertNotIn(
            "If this is a generated project, run `autosync.py`",
            reference,
        )

    def test_powerpoint_capture_uses_native_png_without_pdf_or_rasterization(self):
        helper_source = (ROOT / "scripts" / "helpers" / "powerpoint.py").read_text(
            encoding="utf-8"
        )
        normalized = helper_source.lower()
        clipboard_source = (
            ROOT / "scripts" / "helpers" / "powerpoint_clipboard.swift"
        ).read_text(encoding="utf-8")
        clipboard_normalized = clipboard_source.lower()

        self.assertIn("copy shape range", normalized)
        self.assertIn("save as picture", normalized)
        self.assertIn("save as png file", normalized)
        self.assertIn('"write-png"', normalized)
        self.assertNotIn("pdf", normalized)
        self.assertNotIn("pdftocairo", normalized)
        self.assertIn("nspasteboard.pasteboardtype", clipboard_normalized)
        self.assertIn('case "write-png"', clipboard_normalized)
        self.assertNotIn("nsimage", clipboard_normalized)
        self.assertNotIn("pdf", clipboard_normalized)

    def test_powerpoint_native_jpeg_is_normalized_to_png_without_redrawing(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "selection.jpg"
            output = Path(tmpdir) / "selection.png"
            Image.new("RGB", (9, 7), (23, 45, 67)).save(
                source, format="JPEG", quality=100, subsampling=0
            )

            _normalize_powerpoint_image(source, output)

            self.assertEqual(output.read_bytes()[:8], b"\x89PNG\r\n\x1a\n")
            with Image.open(source) as native, Image.open(output) as normalized:
                self.assertEqual(normalized.mode, "RGBA")
                self.assertEqual(normalized.size, native.size)
                self.assertEqual(normalized.tobytes(), native.convert("RGBA").tobytes())

    def test_extract_notes_directly_from_pptx(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            target = Path(tmpdir) / "lecture.pptx"
            make_fixture_pptx(target)
            markdown = generate_target_markdown(target)

        self.assertIn("# Speaker Notes: lecture", markdown)
        self.assertIn("<!-- lecture-source-slide: 1 -->", markdown)
        self.assertIn("## Slide 1: First Topic", markdown)
        self.assertIn("First paragraph.\nSecond paragraph.", markdown)
        self.assertIn("## Slide 2: Second Topic", markdown)
        self.assertIn("_No speaker notes._", markdown)
        self.assertNotIn("\n1\n", markdown)

    def test_extract_notes_selected_slide_keeps_actual_slide_number(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            target = Path(tmpdir) / "lecture.pptx"
            make_fixture_pptx(target)
            markdown = generate_target_markdown(
                target,
                selected_slides=[2],
            )

        self.assertNotIn("## Slide 1:", markdown)
        self.assertIn("<!-- lecture-source-slide: 2 -->", markdown)
        self.assertIn("## Slide 2: Second Topic", markdown)

    def test_finalize_removes_preview_and_provenance_markers(self):
        draft = """# Lecture title

<!-- source-slides: 4-6 -->
## Core concept

<!-- lecture-source-preview:start -->
![Temporary full-slide reference for slide 4 — not a final lecture-note asset](slide-images/slide_4.png)
<!-- lecture-source-preview:end -->

Concept prose.
"""

        finalized, stats = finalize_markdown(draft)

        self.assertEqual(finalized, "# Lecture title\n\n## Core concept\n\nConcept prose.\n")
        self.assertEqual(stats["preview_blocks_removed"], 1)
        self.assertEqual(stats["provenance_markers_removed"], 1)

    def test_finalize_rejects_unedited_slide_structure(self):
        draft = "# Lecture title\n\n## Slide 4: Core concept\n\nSpeaker notes.\n"

        with self.assertRaisesRegex(ValueError, "slide-number headings"):
            finalize_markdown(draft)

    def test_resolve_slide_shape_selection_finds_requested_object_for_powerpoint(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            target = root / "lecture.pptx"
            make_fixture_pptx(target)

            original = target.read_bytes()
            result = resolve_slide_shape_selection(target, 1, [3])
            self.assertEqual(target.read_bytes(), original)

        self.assertEqual(result["shape_ids"], [3])
        self.assertEqual(result["selected_shape_indices"], [2])
        self.assertEqual(result["selected_top_level_shapes"], 1)
        self.assertEqual(result["shape_names"], ["Picture 3"])
        self.assertAlmostEqual(result["source_width_fraction"], 0.15)
        self.assertEqual(result["recommended_width_percent"], 15)

    def test_resolve_slide_shape_selection_preserves_presentation_structure(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            target = root / "lecture.pptx"
            make_fixture_pptx(target)
            original = target.read_bytes()

            result = resolve_slide_shape_selection(target, 2, [3])

            with zipfile.ZipFile(target, "r") as archive:
                presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
                relationships = ET.fromstring(
                    archive.read("ppt/_rels/presentation.xml.rels")
                )
            slide_ids = presentation.findall(f".//{{{P}}}sldId")
            slide_relationships = [
                relationship
                for relationship in relationships.findall(f"{{{PKG_R}}}Relationship")
                if relationship.get("Type", "").endswith("/slide")
            ]
            theme_relationships = [
                relationship
                for relationship in relationships.findall(f"{{{PKG_R}}}Relationship")
                if relationship.get("Type", "").endswith("/theme")
            ]
            self.assertEqual(target.read_bytes(), original)

        self.assertEqual(result["slide"], 2)
        self.assertEqual(len(slide_ids), 2)
        self.assertEqual(
            [slide_id.get(f"{{{R}}}id") for slide_id in slide_ids],
            ["rIdSlide1", "rIdSlide2"],
        )
        self.assertEqual(len(slide_relationships), 2)
        self.assertEqual(
            [relationship.get("Id") for relationship in slide_relationships],
            ["rIdSlide1", "rIdSlide2"],
        )
        self.assertEqual(len(theme_relationships), 1)

    def test_shape_id_parser_deduplicates_and_validates(self):
        self.assertEqual(parse_shape_ids("7, 3,7"), [7, 3])
        with self.assertRaisesRegex(ValueError, "positive"):
            parse_shape_ids("0")

    def test_slide_extraction_exposes_table_shape_identity(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            slide_path = Path(tmpdir) / "slide1.xml"
            slide_path.write_text(_slide_xml("Table Identity"), encoding="utf-8")

            table = next(
                shape for shape in read_slide_shapes(slide_path)
                if shape["type"] == "table"
            )

        self.assertEqual(table["id"], "7")
        self.assertEqual(table["name"], "Token Table")
        self.assertEqual(table["group_path"], [])
        self.assertEqual((table["rows"], table["cols"]), (1, 1))

    def test_extract_slide_sorts_raw_passthrough_shape_with_geometry(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            slide_path = Path(tmpdir) / "slide1.xml"
            slide_path.write_text(_raw_shape_slide_xml(), encoding="utf-8")

            result = extract_slide(slide_path, 1, verbose=True, json_mode=True)
            raw = next(shape for shape in result["shapes"] if shape["type"] == "raw")

        self.assertEqual(raw["id"], "8")
        self.assertEqual((raw["x"], raw["y"], raw["w"], raw["h"]), (2.0, 4.0, 1.0, 0.5))

    def test_resolve_selected_group_child_requires_parent_group(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            target = root / "lecture.pptx"
            make_fixture_pptx(target)

            with self.assertRaisesRegex(ValueError, "containing group ID"):
                resolve_slide_shape_selection(target, 1, [5])

    def test_extract_assets_preserves_alpha_and_deduplicates_usage(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            target = root / "lecture.pptx"
            output = root / "candidates"
            make_fixture_pptx(target)
            manifest = extract_lecture_assets(target, output, [1, 2])

            self.assertEqual(manifest["summary"]["extracted_assets"], 1)
            self.assertEqual(manifest["summary"]["resolved_picture_usages"], 2)
            self.assertEqual(manifest["summary"]["total_picture_usages"], 2)
            asset = manifest["assets"][0]
            self.assertTrue(asset["has_transparency"])
            self.assertEqual([usage["slide"] for usage in asset["usages"]], [1, 2])
            with Image.open(output / asset["file"]) as image:
                self.assertEqual(image.getpixel((0, 0))[3], 0)

    def test_remove_background_only_when_connected_to_edge(self):
        image = Image.new("RGBA", (7, 7), (255, 255, 255, 255))
        for x in range(2, 5):
            image.putpixel((x, 2), (0, 0, 0, 255))
            image.putpixel((x, 4), (0, 0, 0, 255))
        for y in range(2, 5):
            image.putpixel((2, y), (0, 0, 0, 255))
            image.putpixel((4, y), (0, 0, 0, 255))

        result, stats = remove_edge_background(image, tolerance=0)

        self.assertEqual(result.getpixel((0, 0))[3], 0)
        self.assertEqual(result.getpixel((3, 3)), (255, 255, 255, 255))
        self.assertEqual(result.getpixel((2, 2)), (0, 0, 0, 255))
        self.assertGreater(stats["removed_pixels"], 0)

    def test_background_inference_refuses_ambiguous_corners(self):
        image = Image.new("RGBA", (5, 5), (255, 255, 255, 255))
        image.putpixel((0, 0), (255, 0, 0, 255))
        image.putpixel((4, 0), (0, 255, 0, 255))
        image.putpixel((0, 4), (0, 0, 255, 255))
        image.putpixel((4, 4), (255, 255, 0, 255))

        with self.assertRaisesRegex(ValueError, "Cannot infer a uniform edge background"):
            remove_edge_background(image, tolerance=0)

    def test_remove_large_flat_backdrop_preserves_enclosed_dark_details(self):
        image = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.rectangle((40, 30, 179, 249), fill=(0, 0, 0, 255))
        drawing.ellipse((70, 60, 149, 219), fill=(236, 190, 92, 255))
        drawing.ellipse((92, 105, 108, 121), fill=(0, 0, 0, 255))

        result, stats = remove_large_flat_backdrop(
            image,
            background=(0, 0, 0),
            tolerance=0,
        )

        self.assertEqual(stats["removed_components"], 1)
        self.assertEqual(result.getpixel((45, 35))[3], 0)
        self.assertEqual(result.getpixel((100, 112)), (0, 0, 0, 255))
        self.assertEqual(result.getpixel((100, 160)), (236, 190, 92, 255))

    def test_remove_large_flat_backdrop_keeps_sparse_black_arrow(self):
        image = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.polygon(
            [(40, 130), (260, 130), (260, 90), (360, 150), (260, 210), (260, 170), (40, 170)],
            fill=(0, 0, 0, 255),
        )

        result, stats = remove_large_flat_backdrop(
            image,
            background=(0, 0, 0),
            tolerance=0,
        )

        self.assertEqual(stats["removed_components"], 0)
        self.assertEqual(result.tobytes(), image.tobytes())

    def test_remove_large_flat_backdrop_preserves_intentional_black_panel(self):
        image = Image.new("RGBA", (800, 300), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.rectangle((30, 25, 179, 274), fill=(0, 0, 0, 255))
        drawing.ellipse((55, 50, 154, 249), fill=(236, 190, 92, 255))
        drawing.rectangle((300, 30, 760, 270), fill=(0, 0, 0, 255))
        drawing.line((340, 220, 700, 70), fill=(255, 255, 255, 255), width=8)

        result, stats = remove_large_flat_backdrop(
            image,
            background=(0, 0, 0),
            tolerance=0,
        )

        self.assertEqual(stats["removed_components"], 1)
        self.assertEqual(result.getpixel((35, 30))[3], 0)
        self.assertEqual(result.getpixel((400, 100)), (0, 0, 0, 255))
        self.assertEqual(result.getpixel((600, 112)), (255, 255, 255, 255))

    def test_background_inference_refuses_transparent_corners(self):
        image = Image.new("RGBA", (5, 5), (0, 0, 0, 0))
        image.putpixel((2, 2), (0, 0, 0, 255))

        with self.assertRaisesRegex(ValueError, "fewer than three opaque corners"):
            remove_edge_background(image, tolerance=0)

    def test_trim_preserves_semitransparent_edge_alpha(self):
        image = Image.new("RGBA", (3, 3), (0, 0, 0, 0))
        image.putpixel((1, 1), (20, 40, 60, 128))

        result = trim_transparent(image, padding=2)

        self.assertEqual(result.size, (5, 5))
        self.assertEqual(result.getpixel((2, 2)), (20, 40, 60, 128))

    def test_prepare_and_validate_transparent_asset(self):
        image = Image.new("RGBA", (9, 9), (255, 255, 255, 255))
        image.putpixel((4, 4), (0, 0, 0, 255))
        prepared, _ = prepare_asset(
            image,
            transparent=True,
            background=(255, 255, 255),
            tolerance=0,
            trim=True,
            padding=2,
        )
        self.assertEqual(prepared.size, (5, 5))

        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            prepared.save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png")),
                encoding="utf-8",
            )
            validation = validate_lecture_notes(markdown, assets)

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["linked_assets"], 1)
        self.assertEqual(validation["summary"]["opaque_rasters"], 0)

    def test_light_page_underlay_repairs_bare_white_foreground(self):
        image = Image.new("RGBA", (64, 32), (0, 0, 0, 0))
        ImageDraw.Draw(image).rectangle((10, 14, 53, 17), fill=(255, 255, 255, 255))

        with tempfile.TemporaryDirectory() as tmpdir:
            before = Path(tmpdir) / "before.png"
            after = Path(tmpdir) / "after.png"
            image.save(before)
            self.assertTrue(inspect_light_background_risk(before)["likely_unreadable_on_white"])

            repaired, stats = add_light_background_underlay(image)
            repaired.save(after)

            self.assertTrue(stats["applied"])
            self.assertFalse(inspect_light_background_risk(after)["likely_unreadable_on_white"])
            self.assertEqual(repaired.getpixel((0, 0))[3], 0)
            self.assertEqual(repaired.getpixel((20, 15)), (255, 255, 255, 255))
            self.assertGreater(repaired.getpixel((20, 12))[3], 0)

    def test_light_page_underlay_repairs_white_rule_with_thin_outline(self):
        image = Image.new("RGBA", (640, 80), (0, 0, 0, 0))
        ImageDraw.Draw(image).rectangle(
            (20, 32, 619, 43),
            fill=(255, 255, 255, 255),
            outline=(216, 216, 216, 255),
            width=1,
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            before = Path(tmpdir) / "before.png"
            after = Path(tmpdir) / "after.png"
            image.save(before)
            self.assertTrue(inspect_light_background_risk(before)["likely_unreadable_on_white"])

            repaired, stats = add_light_background_underlay(image)
            repaired.save(after)

            self.assertTrue(stats["applied"])
            self.assertFalse(inspect_light_background_risk(after)["likely_unreadable_on_white"])

    def test_light_page_underlay_repairs_flattened_opaque_group(self):
        image = Image.new("RGBA", (320, 180), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.rectangle((30, 24, 289, 155), fill=(230, 230, 230, 255))
        drawing.rectangle((72, 68, 247, 75), fill=(255, 255, 255, 255))
        drawing.rectangle((156, 48, 163, 123), fill=(255, 255, 255, 255))
        source_horizontal = image.getpixel((100, 71))
        source_vertical = image.getpixel((159, 100))
        source_panel = image.getpixel((40, 40))

        with tempfile.TemporaryDirectory() as tmpdir:
            before = Path(tmpdir) / "flattened-before.png"
            after = Path(tmpdir) / "flattened-after.png"
            image.save(before)
            self.assertTrue(inspect_light_background_risk(before)["likely_unreadable_on_white"])

            repaired, stats = add_light_background_underlay(image)
            repaired.save(after)

            self.assertTrue(stats["applied"])
            self.assertGreaterEqual(stats["overlay_passes"], 1)
            self.assertTrue(stats["resolved"])
            self.assertFalse(inspect_light_background_risk(after)["likely_unreadable_on_white"])
            self.assertEqual(repaired.getpixel((100, 71)), source_horizontal)
            self.assertEqual(repaired.getpixel((159, 100)), source_vertical)
            self.assertEqual(repaired.getpixel((40, 40)), source_panel)
            self.assertEqual(repaired.getpixel((0, 0))[3], 0)

    def test_light_page_detector_accepts_outlined_white_arrow_fill(self):
        image = Image.new("RGBA", (360, 140), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.polygon(
            [
                (24, 52),
                (238, 52),
                (238, 24),
                (336, 70),
                (238, 116),
                (238, 88),
                (24, 88),
            ],
            fill=(255, 255, 255, 255),
            outline=(40, 40, 40, 255),
            width=5,
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            path = Path(tmpdir) / "outlined-arrow.png"
            image.save(path)
            self.assertFalse(inspect_light_background_risk(path)["likely_unreadable_on_white"])

        repaired, stats = add_light_background_underlay(image)
        self.assertFalse(stats["applied"])
        self.assertEqual(repaired.tobytes(), image.tobytes())

    def test_light_page_detector_accepts_compact_white_fill_inside_color(self):
        image = Image.new("RGBA", (96, 64), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.ellipse((12, 6, 64, 58), fill=(250, 210, 60, 255))
        drawing.ellipse((28, 22, 48, 42), fill=(255, 255, 255, 255))

        with tempfile.TemporaryDirectory() as tmpdir:
            path = Path(tmpdir) / "colored-enclosure.png"
            image.save(path)
            self.assertFalse(inspect_light_background_risk(path)["likely_unreadable_on_white"])

        repaired, stats = add_light_background_underlay(image)
        self.assertFalse(stats["applied"])
        self.assertEqual(repaired.tobytes(), image.tobytes())

    def test_light_page_detector_rejects_dense_glyph_with_partial_backing(self):
        image = Image.new("RGBA", (128, 96), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.rectangle((54, 28, 73, 29), fill=(40, 44, 48, 255))
        drawing.rectangle((54, 66, 73, 67), fill=(40, 44, 48, 255))
        drawing.rectangle((48, 32, 79, 63), fill=(255, 255, 255, 255))

        with tempfile.TemporaryDirectory() as tmpdir:
            before = Path(tmpdir) / "partial-backing.png"
            after = Path(tmpdir) / "repaired.png"
            image.save(before)
            self.assertTrue(inspect_light_background_risk(before)["likely_unreadable_on_white"])

            repaired, stats = add_light_background_underlay(image)
            repaired.save(after)

            self.assertTrue(stats["applied"])
            self.assertFalse(inspect_light_background_risk(after)["likely_unreadable_on_white"])

    def test_detectors_accept_white_filled_circular_illustration(self):
        image = Image.new("RGBA", (240, 240), (0, 0, 0, 0))
        drawing = ImageDraw.Draw(image)
        drawing.ellipse(
            (12, 12, 227, 227),
            fill=(250, 250, 250, 255),
            outline=(64, 64, 64, 255),
            width=6,
        )
        drawing.line((120, 120, 120, 48), fill=(40, 40, 40, 255), width=8)
        drawing.line((120, 120, 172, 76), fill=(40, 40, 40, 255), width=8)
        drawing.line((120, 120, 178, 178), fill=(190, 0, 0, 255), width=3)

        with tempfile.TemporaryDirectory() as tmpdir:
            path = Path(tmpdir) / "clock-face.png"
            image.save(path)
            self.assertFalse(inspect_light_background_risk(path)["likely_unreadable_on_white"])
            self.assertFalse(inspect_canvas_risk(path)["likely_canvas"])

        repaired, stats = add_light_background_underlay(image)
        self.assertFalse(stats["applied"])
        self.assertEqual(repaired.tobytes(), image.tobytes())

    def test_strict_validator_rejects_bare_white_foreground(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (64, 32), (0, 0, 0, 0))
            ImageDraw.Draw(image).rectangle((10, 14, 53, 17), fill=(255, 255, 255, 255))
            image.save(assets / "white-line.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![White line](lecture-notes-assets/white-line.png)"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertEqual(validation["summary"]["light_background_risk_rasters"], 1)
        self.assertTrue(any(
            "unsupported source-white foreground" in error
            for error in validation["errors"]
        ))

    @unittest.skipUnless(shutil.which("pandoc"), "pandoc is required")
    def test_build_lecture_html_is_white_and_byte_embedded(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (8, 6), (20, 120, 160, 255))
            image.putpixel((0, 0), (0, 0, 0, 0))
            asset = assets / "concept.png"
            image.save(asset)
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )

            expected_bytes = asset.read_bytes()
            document, asset_count = build_lecture_html(markdown, assets)

        encoded = base64.b64encode(expected_bytes).decode("ascii")
        self.assertEqual(asset_count, 1)
        self.assertIn("color-scheme: only light", document)
        self.assertIn("html { background: #ffffff; }", document)
        self.assertNotIn("color-scheme: dark", document)
        self.assertIn(f"data:image/png;base64,{encoded}", document)
        self.assertIn('data-asset="concept.png"', document)

    def test_validator_accepts_source_sized_raw_html_image(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(
                assets / "concept.png"
            )
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    '<img src="lecture-notes-assets/concept.png" '
                    'alt="Concept diagram" width="42.50%" '
                    'style="display: block; width: 42.50%; max-width: 100%; '
                    'height: auto; margin: 1.6rem auto;" />'
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["warnings"], [])
        self.assertEqual(validation["summary"]["image_links"], 1)
        self.assertEqual(validation["summary"]["linked_assets"], 1)

    def test_validator_rejects_unsized_markdown_image(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(
                assets / "concept.png"
            )
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Lecture visual must preserve its source-relative slide size with a raw HTML "
            '<img> tag and an explicit percentage width: '
            "lecture-notes-assets/concept.png",
            validation["errors"],
        )

    def test_visual_ledger_accepts_linked_keep_and_explicit_nonspatial_omit(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png")),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Arrow-linked decorative flourish",
                        "omit",
                        "No instructional spatial relationship; ornamental duplicate.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["visual_ledger_rows"], 2)
        self.assertEqual(validation["summary"]["visual_ledger_kept"], 1)

    def test_visual_ledger_accepts_concise_alternate_headers(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                "| Concept | Source family | Visual content | Decision | Editorial reason |\n"
                "|---|---|---|---|---|\n"
                "| Architecture | 1 | Encoder stack | keep | Final `concept.png`; QA passed. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertEqual(validation["errors"], [])

    def test_visual_ledger_rejects_scene_dismissed_as_redundant_with_sentence(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    (
                        "Character scene for word-sense disambiguation",
                        "omit",
                        "Decoration adds nothing beyond the retained sentence and phrase.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "replaces a diagrammatic candidate with text" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_unaudited_single_asset_progression(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "final.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Progressive diagram](lecture-notes-assets/final.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                "# Visual coverage ledger\n\n"
                "| Teaching claim | Source slide(s) / build family | Candidate visual | "
                "Disposition | Reason / QA result |\n"
                "|---|---|---|---|---|\n"
                "| Limitation then solution | 4-8 progressive build | Diagram states | "
                "`keep` | Final state retained as `final.png`. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "collapses a progressive family" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_keep_that_discards_failed_component(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "summary.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Analogy summary](lecture-notes-assets/summary.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    (
                        "Clock analogy illustration",
                        "keep",
                        "Final `summary.png`; the concrete illustration could not pass "
                        "validation and was rejected, but its idea remains in text.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "part of the teaching visual was discarded" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_requires_claim_and_source_slide_columns(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                "| Candidate visual | Disposition | Reason / QA result |\n"
                "|---|---|---|\n"
                "| Architecture | keep | Final `concept.png`; QA passed. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "must contain Teaching claim, Source slide(s)" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_source_slide_gaps(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 3)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(3, 2), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(_content_ledger(3), encoding="utf-8")
            visual_ledger = root / "visual-ledger.md"
            visual_ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=visual_ledger,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertTrue(any(
            "Visual coverage ledger does not account for source slide(s): 3" in error
            for error in validation["errors"]
        ))
        self.assertEqual(validation["summary"]["visual_ledger_covered_slides"], 2)

    def test_visual_ledger_rejects_renderer_failure_as_omit(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept diagram](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Task-head pipeline",
                        "omit",
                        "A renderer wrapped its labels, so a Markdown table replaces it.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "cites a rendering or extraction failure" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_diagram_replaced_by_text_without_spatial_reason(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept diagram](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Progressive before/after state",
                        "omit",
                        "A Markdown table communicates the labels.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "without stating why there is no instructional spatial relationship" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_nonduplicate_diagram_replaced_by_text(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Base-versus-large stack diagram",
                        "omit",
                        "No instructional spatial relationship; a Markdown table has the values.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "replaces a non-duplicate diagrammatic candidate with text" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_scene_or_analogy_replaced_by_narrative(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Coreference scene and database analogy",
                        "omit",
                        "The same idea is fully explained in the narrative.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "replaces a diagrammatic candidate with text" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_unique_visual_reclassified_after_contrast_failure(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    (
                        "Not a visual candidate",
                        "omit",
                        "The learner narrative preserves the unique three-dimensional "
                        "mapping, while another retained layer asset preserves a related "
                        "claim. The source illustration has unsupported white foreground "
                        "on the required white page.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "cites a rendering or extraction failure" in error
            for error in validation["errors"]
        ))
        self.assertTrue(any(
            "admits that a unique instructional visual was replaced" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_does_not_treat_conceptual_contrast_as_render_failure(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    (
                        "Staged wishlist words",
                        "omit",
                        "The recurrent contrast is retained in prose; the source objects "
                        "introduce no instructional spatial relationship.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertFalse(any(
            "cites a rendering or extraction failure" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_checks_claim_when_candidate_is_reclassified_nonvisual(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                "# Visual coverage ledger\n\n"
                "| Teaching claim | Source slide(s) / build family | Candidate visual | "
                "Disposition | Reason / QA result |\n"
                "|---|---|---|---|---|\n"
                "| Transformer depth across sequence, embedding, and stacked layers | 192 | "
                "Not a visual candidate | omit | The learner narrative preserves the idea. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "replaces a diagrammatic candidate with text" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_accepts_exact_retained_diagram_repetition(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Progressive architecture diagram",
                        "omit",
                        "No instructional spatial relationship; exact visual repetition of the "
                        "retained asset `concept.png`.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertEqual(validation["errors"], [])

    def test_visual_ledger_rejects_repeat_with_different_worked_example_labels(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    _sized_image("concept.png") + "\n\nShared explanation for both slides."
                ),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _visual_text_pptx(
                source_pptx,
                [
                    "they crossed the street input sentence tokenization word embeddings",
                    "bank of the river attention example contextual transformation",
                ],
            )
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(
                "# Speaker Notes: Lecture\n\n"
                "<!-- lecture-source-slide: 1 -->\n## Slide 1: Example\n\n"
                "Shared explanation for both slides.\n\n"
                "<!-- lecture-source-slide: 2 -->\n## Slide 2: Example\n\n"
                "Shared explanation for both slides.\n",
                encoding="utf-8",
            )
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                "# Content coverage ledger\n\n"
                "| Source slide(s) | Source details | Destination | Disposition | Reason |\n"
                "|---|---|---|---|---|\n"
                "| 1-2 | 1: Shared explanation for both slides.<br>"
                "2: Shared explanation for both slides. | Core Concept | merge | Kept. |\n",
                encoding="utf-8",
            )
            visual_ledger = root / "visual-ledger.md"
            visual_ledger.write_text(
                "# Visual coverage ledger\n\n"
                "| Teaching claim | Source slide(s) | Candidate visual | Disposition | Reason |\n"
                "|---|---|---|---|---|\n"
                "| Bank example | 2 | Context pipeline | keep | Final `concept.png`; QA passed. |\n"
                "| Pronoun example | 1 | Context pipeline | omit | No instructional spatial "
                "relationship; exact visual repetition of retained asset `concept.png`. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=visual_ledger,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertTrue(any(
            "different labels or worked examples" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_accepts_progressive_equations_as_math(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("concept.png", "Concept")),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Progressive equation reveal",
                        "omit",
                        "The equations are transcribed as display math; placement carries no "
                        "instructional spatial relationship.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertEqual(validation["errors"], [])

    def test_visual_ledger_rejects_markdown_claimed_as_exact_visual_repeat(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    (
                        "Masked-word prediction and loss arrows",
                        "omit",
                        "The task and loss sequence are preserved as an ordered Markdown list. "
                        "This candidate is an exact visual duplicate of the retained Markdown "
                        "content; no instructional spatial relationship is lost.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "another retained visual asset" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_overview_replaced_by_detailed_diagram(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(
                assets / "self-attention-block.png"
            )
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "![Detailed block](lecture-notes-assets/self-attention-block.png)"
                ),
                encoding="utf-8",
            )
            ledger = root / "visual-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    (
                        "Detailed architecture diagram",
                        "keep",
                        "Final asset `self-attention-block.png`; QA passed.",
                    ),
                    (
                        "High-level input/block/output boxes",
                        "omit",
                        "This is an exact conceptual recap of the retained detailed "
                        "`self-attention-block.png`; the mapping is preserved in prose. "
                        "This candidate is an exact visual duplicate of the retained Markdown "
                        "content; no instructional spatial relationship is lost.",
                    ),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "another retained visual asset" in error
            for error in validation["errors"]
        ))

    def test_visual_ledger_rejects_unresolved_retry(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "concept.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Concept diagram](lecture-notes-assets/concept.png)"),
                encoding="utf-8",
            )
            ledger = root / "visual-coverage-ledger.md"
            ledger.write_text(
                _visual_ledger([
                    ("Architecture diagram", "keep", "Final asset `concept.png`; QA passed."),
                    ("Model-output state", "retry", "PowerPoint export still required."),
                ]),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                visual_ledger_path=ledger,
            )

        self.assertTrue(any(
            "remains retry; resolve it before delivery" in error
            for error in validation["errors"]
        ))

    def test_validator_rejects_raw_html_image_without_alt(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(
                assets / "concept.png"
            )
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    '<img src="lecture-notes-assets/concept.png" width="42.50%" />'
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Raw HTML image is missing an alt attribute: "
            "lecture-notes-assets/concept.png",
            validation["errors"],
        )
        self.assertIn(
            "Image link has empty alt text: lecture-notes-assets/concept.png",
            validation["errors"],
        )

    def test_validator_rejects_raw_html_data_uri(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    '<img src="data:image/png;base64,AAAA" alt="Embedded diagram" />'
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Image link must be local, not remote or data-based: "
            "data:image/png;base64,AAAA",
            validation["errors"],
        )

    def test_validator_rejects_css_background_behind_transparent_image(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "diagram.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    '<img src="lecture-notes-assets/diagram.png" alt="Diagram" '
                    'style="width: 50%; background: #000000;" />'
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertTrue(any(
            "Image CSS must not paint a rectangular background" in error
            for error in validation["errors"]
        ))

    def test_validator_warns_for_opaque_asset_by_default(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGB", (8, 6), (20, 40, 60)).save(assets / "screenshot.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("screenshot.png", "Application screenshot")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertEqual(validation["errors"], [])
        self.assertIn(
            "Opaque raster asset (inspect whether transparency is appropriate): screenshot.png",
            validation["warnings"],
        )

    def test_strict_transparency_rejects_unapproved_opaque_asset(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGB", (8, 6), (20, 40, 60)).save(assets / "diagram.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "![Native diagram](lecture-notes-assets/diagram.png)"
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertTrue(any(
            "Opaque raster asset is not explicitly allowed in strict mode: diagram.png"
            in error
            for error in validation["errors"]
        ))

    def test_strict_transparency_accepts_exact_opaque_allowlist(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGB", (8, 6), (20, 40, 60)).save(assets / "screenshot.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("screenshot.png", "Application screenshot")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
                allowed_opaque=["screenshot.png"],
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["warnings"], [])
        self.assertEqual(validation["summary"]["allowed_opaque_rasters"], 1)

    def test_strict_transparency_rejects_stale_opaque_allowlist_entry(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (8, 6), (20, 40, 60, 0)).save(assets / "diagram.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "![Native diagram](lecture-notes-assets/diagram.png)"
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
                allowed_opaque=["diagram.png"],
            )

        self.assertIn(
            "Allowed opaque asset is not a linked opaque raster: diagram.png",
            validation["errors"],
        )

    def test_strict_transparency_rejects_transparent_padding_around_slide_canvas(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (200, 120), (0, 0, 0, 0))
            ImageDraw.Draw(image).rectangle((8, 8, 191, 111), fill=(0, 0, 0, 255))
            image.save(assets / "cropped-slide.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "![Cropped slide](lecture-notes-assets/cropped-slide.png)"
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertTrue(any(
            "appears to retain a slide-sized opaque canvas: cropped-slide.png" in error
            for error in validation["errors"]
        ))
        self.assertEqual(validation["summary"]["likely_canvas_rasters"], 1)

    def test_strict_transparency_accepts_sparse_transparent_diagram(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (200, 120), (0, 0, 0, 0))
            draw = ImageDraw.Draw(image)
            draw.rectangle((20, 40, 70, 80), fill=(20, 40, 60, 255))
            draw.rectangle((130, 40, 180, 80), fill=(80, 100, 120, 255))
            draw.line((70, 60, 130, 60), fill=(200, 30, 30, 255), width=4)
            image.save(assets / "diagram.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("diagram.png", "Diagram")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["likely_canvas_rasters"], 0)

    def test_strict_transparency_rejects_internal_flat_cutout_backdrop(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
            drawing = ImageDraw.Draw(image)
            drawing.rectangle((40, 30, 179, 249), fill=(0, 0, 0, 255))
            drawing.ellipse((70, 60, 149, 219), fill=(236, 190, 92, 255))
            image.save(assets / "cutout.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("cutout.png", "Cutout subject")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertTrue(any(
            "large flat opaque rectangle behind foreground" in error
            for error in validation["errors"]
        ))
        self.assertEqual(validation["summary"]["flat_backdrop_rasters"], 1)

    def test_strict_transparency_finds_cutout_beside_intentional_black_panel(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (800, 300), (0, 0, 0, 0))
            drawing = ImageDraw.Draw(image)
            drawing.rectangle((30, 25, 179, 274), fill=(0, 0, 0, 255))
            drawing.ellipse((55, 50, 154, 249), fill=(236, 190, 92, 255))
            drawing.rectangle((300, 30, 760, 270), fill=(0, 0, 0, 255))
            drawing.line((340, 220, 700, 70), fill=(255, 255, 255, 255), width=8)
            image.save(assets / "mixed.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("mixed.png", "Cutout and equation panel")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertTrue(any(
            "large flat opaque rectangle behind foreground" in error
            for error in validation["errors"]
        ))
        self.assertEqual(validation["summary"]["flat_backdrop_rasters"], 1)

    def test_strict_transparency_accepts_removed_flat_cutout_backdrop(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (400, 300), (0, 0, 0, 0))
            drawing = ImageDraw.Draw(image)
            drawing.rectangle((40, 30, 179, 249), fill=(0, 0, 0, 255))
            drawing.ellipse((70, 60, 149, 219), fill=(236, 190, 92, 255))
            cleaned, stats = remove_large_flat_backdrop(
                image,
                background=(0, 0, 0),
                tolerance=0,
            )
            self.assertEqual(stats["removed_components"], 1)
            cleaned.save(assets / "cutout.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("cutout.png", "Cutout subject")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["flat_backdrop_rasters"], 0)

    def test_strict_transparency_accepts_exact_canvas_allowlist(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (200, 120), (0, 0, 0, 0))
            ImageDraw.Draw(image).rectangle((8, 8, 191, 111), fill=(0, 0, 0, 255))
            image.save(assets / "intrinsic-panel.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(_sized_image("intrinsic-panel.png", "Intrinsic panel")),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
                allowed_canvas=["intrinsic-panel.png"],
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["allowed_canvas_rasters"], 1)

    def test_strict_transparency_rejects_strong_canvas_even_when_allowlisted(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            image = Image.new("RGBA", (200, 120), (0, 0, 0, 0))
            ImageDraw.Draw(image).rectangle((2, 2, 197, 117), fill=(0, 0, 0, 255))
            image.save(assets / "slide-canvas.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Canvas](lecture-notes-assets/slide-canvas.png)"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
                allowed_canvas=["slide-canvas.png"],
            )

        self.assertTrue(any(
            "strongly retains a flat slide canvas and cannot use --allow-canvas" in error
            for error in validation["errors"]
        ))

    def test_strict_transparency_rejects_stale_canvas_allowlist_entry(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (20, 20), (0, 0, 0, 0)).save(assets / "diagram.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("![Diagram](lecture-notes-assets/diagram.png)"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                strict_transparency=True,
                allowed_canvas=["diagram.png"],
            )

        self.assertIn(
            "Allowed canvas asset is not a linked likely-canvas raster: diagram.png",
            validation["errors"],
        )

    def test_source_content_validation_accepts_complete_coverage(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(" ".join(["learner"] * 20)),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 3)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(3, 20), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(_content_ledger(3), encoding="utf-8")

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["source_note_slides"], 3)
        self.assertEqual(validation["summary"]["content_ledger_covered_slides"], 3)
        self.assertEqual(
            validation["details"]["inputs"]["content_ledger"]["text"],
            _content_ledger(3),
        )
        json.dumps(validation)

    def test_source_content_validation_rejects_omitted_orientation_narrative(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("Core concept detail is retained for the learner."),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 2)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(
                "# Speaker Notes: Lecture\n\n"
                "<!-- lecture-source-slide: 1 -->\n## Slide 1: Welcome\n\n"
                "Welcome to this session.\n\n"
                "<!-- lecture-source-slide: 2 -->\n## Slide 2: Concept\n\n"
                "Core concept detail is retained.\n",
                encoding="utf-8",
            )
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                "# Content coverage ledger\n\n"
                "| Source slide(s) | Source details | Destination | Disposition | Reason |\n"
                "|---|---|---|---|---|\n"
                "| 1 | — | — | omit | Welcome and orientation only. |\n"
                "| 2 | 2: Core concept detail is retained. | Core Concept | retain | Kept. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertIn(
            "Content ledger and final notes omit substantive speaker narrative from "
            "source slide(s): 1; only slides with no narrative after stage-direction "
            "removal may be omitted",
            validation["errors"],
        )

    def test_source_content_validation_accepts_selected_deck_range(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(" ".join(["learner"] * 20)),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 5)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(
                "# Speaker Notes: Lecture\n\n"
                "<!-- lecture-source-slide: 2 -->\n## Slide 2: Topic\n"
                "<!-- lecture-source-slide: 3 -->\n## Slide 3: Topic\n"
                + "concept prose "
                + "source " * 18,
                encoding="utf-8",
            )
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                _content_ledger(5, covered="2-3"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
                source_slides_spec="2-3",
            )

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["source_slides"], 5)
        self.assertEqual(validation["summary"]["source_selected_slides"], 2)

    def test_source_content_validation_requires_source_detail_column(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 1)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(1, 4), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                "| Source slide(s) | Teaching unit | Destination | Disposition | Reason |\n"
                "|---|---|---|---|---|\n"
                "| 1 | Core | Core Concept | retain | Retained. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertTrue(any(
            "must contain Source slide(s), Source details" in error
            for error in validation["errors"]
        ))

    def test_source_content_validation_accepts_claim_level_paraphrase(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "Human power was followed by fire, water, and wind power."
                ),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 2)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(
                "# Speaker Notes: Lecture\n\n"
                "<!-- lecture-source-slide: 1 -->\n## Slide 1: Power\n"
                "For centuries, we had human power.\n"
                "<!-- lecture-source-slide: 2 -->\n## Slide 2: Engines\n"
                "Then came the internal combustion engine, turbo engine, and hybrid engine.\n",
                encoding="utf-8",
            )
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                "| Source slide(s) | Teaching unit | Source details | Destination | "
                "Disposition | Reason |\n"
                "|---|---|---|---|---|---|\n"
                "| 1-2 | Power sequence | 1: centuries of human power<br>"
                "2: three later engine types | "
                "Core Concept | retain | Retained. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertEqual(validation["errors"], [])

    def test_source_content_validation_rejects_missing_teaching_point_account(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("Human power began the sequence."),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 2)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(
                "# Speaker Notes: Lecture\n\n"
                "<!-- lecture-source-slide: 1 -->\n## Slide 1: Power\n"
                "For centuries, we had human power.\n"
                "<!-- lecture-source-slide: 2 -->\n## Slide 2: Engines\n"
                "Then came the internal combustion engine.\n",
                encoding="utf-8",
            )
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                "| Source slide(s) | Teaching unit | Source details | Destination | "
                "Disposition | Reason |\n"
                "|---|---|---|---|---|---|\n"
                "| 1-2 | Power sequence | 1: human power | "
                "Core Concept | retain | Retained. |\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertTrue(any(
            "lacks a teaching-point account for retained speaker-note slide(s): 2" in error
            for error in validation["errors"]
        ))

    def test_source_content_validation_rejects_missing_last_note_slide(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown("learner " * 20), encoding="utf-8")
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 3)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(2, 20), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(_content_ledger(3), encoding="utf-8")

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertTrue(any(
            "must be exactly slides 1 through 3 in order (missing 3)" in error
            for error in validation["errors"]
        ))

    def test_source_content_validation_rejects_ledger_gap(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown("learner " * 20), encoding="utf-8")
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 3)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(3, 20), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(
                _content_ledger(3, covered="1-2"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertIn(
            "Content coverage ledger does not account for source slide(s): 3",
            validation["errors"],
        )

    def test_source_content_validation_records_low_narrative_ratio_without_gating(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 1)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(1, 100), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(_content_ledger(1), encoding="utf-8")

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertEqual(validation["errors"], [])
        self.assertLess(validation["summary"]["narrative_ratio"], 1)

    def test_source_content_validation_does_not_treat_word_parity_as_completeness(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(" ".join(["learner"] * 13)),
                encoding="utf-8",
            )
            source_pptx = root / "source.pptx"
            _count_only_pptx(source_pptx, 1)
            source_notes = root / "speaker-notes.md"
            source_notes.write_text(_source_notes(1, 20), encoding="utf-8")
            content_ledger = root / "content-ledger.md"
            content_ledger.write_text(_content_ledger(1), encoding="utf-8")

            validation = validate_lecture_notes(
                markdown,
                assets,
                source_pptx=source_pptx,
                source_notes_path=source_notes,
                content_ledger_path=content_ledger,
            )

        self.assertEqual(validation["errors"], [])
        self.assertAlmostEqual(validation["summary"]["narrative_ratio"], 0.95)

    def test_validator_accepts_complete_nested_table_of_contents(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(_lecture_markdown(), encoding="utf-8")

            validation = validate_lecture_notes(markdown, assets)

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["toc_links"], 2)

    def test_validator_rejects_missing_table_of_contents(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                "# Lecture\n\nOpening paragraph.\n\n## Core Concept\n\nConcept prose.\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Missing required ## Table of Contents after the title/opening paragraph",
            validation["errors"],
        )

    def test_validator_rejects_stale_or_incomplete_table_of_contents(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown().replace(
                    "  - [Worked Example](#worked-example)\n",
                    "  - [Old Example](#old-example)\n",
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Table of Contents links must match every ## and ### content heading "
            "exactly, in document order, using GitHub-style anchors",
            validation["errors"],
        )

    def test_validator_rejects_flat_subsection_link(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown().replace(
                    "  - [Worked Example](#worked-example)",
                    "- [Worked Example](#worked-example)",
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Nest ### subsection links under their ## section links",
            validation["errors"],
        )

    def test_validator_uses_github_style_heading_anchors(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                "# Lecture\n\nOpening paragraph.\n\n"
                "## Table of Contents\n\n"
                "- [Pre-train–Then–Fine-tune](#pre-trainthenfine-tune)\n\n"
                "## Pre-train–Then–Fine-tune\n\nConcept prose.\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertEqual(validation["errors"], [])
        self.assertEqual(validation["summary"]["toc_links"], 1)

    def test_validator_rejects_nonstandard_math_delimiters(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown("Inline \\(x\\).\n\n\\[y = 2\\]"),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Use $...$ and $$...$$ for Markdown math, not \\(...\\) or \\[...\\]",
            validation["errors"],
        )

    def test_validator_rejects_temporary_full_slide_reference(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            Image.new("RGBA", (4, 4), (0, 0, 0, 0)).save(assets / "slide_2.png")
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                _lecture_markdown(
                    "![Slide reference](lecture-notes-assets/slide_2.png)"
                ),
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Temporary full-slide reference leaked into final lecture notes: "
            "lecture-notes-assets/slide_2.png",
            validation["errors"],
        )

    def test_validator_rejects_source_slide_structure_and_provenance(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            assets = root / "lecture-notes-assets"
            assets.mkdir()
            markdown = root / "lecture-notes.md"
            markdown.write_text(
                "# Speaker Notes: Lecture\n\n<!-- source-slides: 2-3 -->\n"
                "## Slide 2: Concept\n\nDraft prose.\n",
                encoding="utf-8",
            )

            validation = validate_lecture_notes(markdown, assets)

        self.assertIn(
            "Source-slide provenance remains; run finalize_lecture_notes.py",
            validation["errors"],
        )
        self.assertIn(
            "Slide-by-slide source structure remains; organize the final notes by concept",
            validation["errors"],
        )

    def test_read_slide_size(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            target = Path(tmpdir) / "lecture.pptx"
            make_fixture_pptx(target)
            width, height = read_slide_size(target)
        self.assertAlmostEqual(width, 13.333333, places=5)
        self.assertAlmostEqual(height, 7.5, places=5)


if __name__ == "__main__":
    unittest.main()
