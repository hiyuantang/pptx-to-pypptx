#!/usr/bin/env python3
"""Validate lecture-note image links and local asset hygiene."""

import argparse
import html
import json
import re
import sys
import unicodedata
import zipfile
from collections.abc import Iterable
from difflib import SequenceMatcher
from pathlib import Path
from urllib.parse import unquote, urlparse
from xml.etree import ElementTree as ET

from helpers.lecture_assets import (
    inspect_canvas_risk,
    inspect_light_background_risk,
    inspect_raster,
    sha256_file,
)
from helpers.pptx_utils import count_slides, parse_slide_range


MARKDOWN_IMAGE_LINK = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
HTML_IMAGE_TAG = re.compile(r"<img\b[^>]*>", re.IGNORECASE | re.DOTALL)
HTML_ATTRIBUTE = re.compile(
    r"(?P<name>[A-Za-z_:][-A-Za-z0-9_:.]*)\s*=\s*"
    r"(?:\"(?P<double>[^\"]*)\"|'(?P<single>[^']*)')"
)
FENCED_CODE = re.compile(r"```.*?```", re.DOTALL)
NONSTANDARD_MATH_DELIMITER = re.compile(r"\\(?:\(|\)|\[|\])")
MARKDOWN_MEDIA = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg"}
TEMPORARY_SLIDE_IMAGE = re.compile(r"(?i)^slide[_-]?\d+\.(?:png|jpe?g|webp)$")
SOURCE_PROVENANCE = re.compile(
    r"(?mi)<!--[ \t]*(?:lecture-source-slide|source-slides?)[ \t]*:"
)
SLIDE_HEADING = re.compile(r"(?mi)^#{1,6}[ \t]+slide[ \t]+\d+\b")
SOURCE_TITLE = re.compile(r"(?mi)^#[ \t]+speaker notes[ \t]*:")
MARKDOWN_HEADING = re.compile(
    r"(?m)^(#{1,6})[ \t]+(.+?)(?:[ \t]+#+)?[ \t]*$"
)
TOC_LIST_ITEM = re.compile(
    r"(?m)^([ \t]*)[-*+][ \t]+\[([^]]+)\]\(#([^)]+)\)[ \t]*$"
)
VISUAL_LEDGER_MEDIA = re.compile(
    r"(?i)(?<![-A-Za-z0-9_.])([A-Za-z0-9][A-Za-z0-9_.-]*\.(?:png|jpe?g|gif|webp|svg))"
)
VISUAL_LEDGER_RENDER_FAILURE = re.compile(
    r"(?i)\b(?:powerpoint|render(?:er|ing|ed)?|font substitution|"
    r"wrapp?(?:ed|ing|s)?|clipp?(?:ed|ing)?|blank|illegible|layout|geometry|"
    r"extract(?:ion|ed|ing)?|opaque|transparen(?:cy|t)|contrast|foreground|"
    r"background|white[ -]page|light[ -]page)\b"
)
VISUAL_LEDGER_HIGH_RISK = re.compile(
    r"(?i)\b(?:diagrams?|pipelines?|architectures?|flows?|process(?:es)?|"
    r"before[/-]after|before-and-after|workflow|state|model output|annotated|"
    r"task heads?|head pipelines?|scenes?|analog(?:y|ies)|illustrations?|cartoons?|"
    r"photographs?|photos?|screenshots?|charts?|timelines?|plots?|graphs?|maps?|"
    r"geometr(?:y|ies)|spatial relationships?|worked visuals?|arrows?|mappings?|"
    r"three[ -]dimensional|3[ -]?d|stack(?:ed|ing)? layers?)\b|"
    r"\binput[/\-](?:[A-Za-z]+[/\-])?output\b"
)
VISUAL_LEDGER_TEXT_SUBSTITUTE = re.compile(
    r"(?i)\b(?:markdown|prose|narrative|explanation|described?|written|table|list|"
    r"equation|math|text|sentence|phrase|inline)\b"
)
VISUAL_LEDGER_NO_SPATIAL = re.compile(
    r"(?i)\bno instructional spatial relationship\b"
)
VISUAL_LEDGER_EXACT_REPEAT = re.compile(
    r"(?i)\b(?:exact(?: or near-exact)?|near-exact)\b.*"
    r"\b(?:repeat|repetition|duplicate)\b"
)
VISUAL_LEDGER_RETAINED_VISUAL = re.compile(
    r"(?i)\bretained\b.{0,80}(?:\b(?:visual|diagram|figure|image|asset|scene|state|frame)\b|"
    r"[A-Za-z0-9_.-]+\.(?:png|jpe?g|gif|webp|svg))"
)
VISUAL_LEDGER_PROGRESSIVE = re.compile(r"(?i)\bprogressive\b")
VISUAL_LEDGER_NO_DISTINCT_EARLIER_STATE = re.compile(
    r"(?i)(?:\bno\b.*\b(?:earlier|intermediate)\b.*\bdistinct\b|"
    r"\b(?:earlier|intermediate)\b.*\bno\b.*\bdistinct\b)"
)
VISUAL_LEDGER_UNRESOLVED_DISCARD = re.compile(
    r"(?i)\b(?:could not pass|failed (?:the )?(?:validator|validation)|"
    r"(?:was|were) (?:rejected|discarded|excluded|omitted)|not retained)\b"
)
VISUAL_LEDGER_UNIQUE_VISUAL_ADMISSION = re.compile(
    r"(?i)(?:"
    r"\buniqu(?:e|ely)\b.{0,100}\b(?:visual|diagram|figure|illustration|scene|state|"
    r"mapping|relationship|architecture|flow|pipeline|geometry|three[ -]dimensional|"
    r"3[ -]?d)\b|"
    r"\b(?:visual|diagram|figure|illustration|scene|state|mapping|relationship|"
    r"architecture|flow|pipeline|geometry|three[ -]dimensional|3[ -]?d)\b.{0,100}"
    r"\buniqu(?:e|ely)\b"
    r")"
)
VISUAL_LEDGER_RESOLVED_REEXPORT = re.compile(
    r"(?i)\b(?:re-exported|reextracted|re-extracted|resolved|final asset .{0,80}"
    r"(?:passes|passed))\b"
)
IMAGE_BACKGROUND_STYLE = re.compile(
    r"(?i)(?:^|;)\s*background(?:-color|-image)?\s*:"
)
SOURCE_RELATIVE_WIDTH = re.compile(r"^\s*(\d+(?:\.\d+)?)%\s*$")
SOURCE_SLIDE_MARKER = re.compile(
    r"(?i)<!--[ \t]*lecture-source-slide[ \t]*:[ \t]*(\d+)[ \t]*-->"
)
SOURCE_PREVIEW_BLOCK = re.compile(
    r"<!--[ \t]*lecture-source-preview:start[ \t]*-->.*?"
    r"<!--[ \t]*lecture-source-preview:end[ \t]*-->",
    re.IGNORECASE | re.DOTALL,
)
HTML_COMMENT = re.compile(r"<!--.*?-->", re.DOTALL)
CONTENT_WORD = re.compile(r"\b[\w'-]+\b", re.UNICODE)
CONTENT_SLIDE_NUMBER = re.compile(r"\d+(?:[ \t]*[-–—][ \t]*\d+)?")
CONTENT_DETAIL_BREAK = re.compile(r"(?i)<br\s*/?>")
CONTENT_DETAIL_ENTRY = re.compile(r"^\s*(\d+)\s*:\s*(.+?)\s*$")


def _has_exact_retained_visual_repeat(reason: str) -> bool:
    """Return whether one sentence identifies an exact retained visual repeat."""

    sentences = re.split(r"[.!?;]+(?:\s+|$)", reason)
    return any(
        VISUAL_LEDGER_EXACT_REPEAT.search(sentence)
        and VISUAL_LEDGER_RETAINED_VISUAL.search(sentence)
        for sentence in sentences
    )


def _link_target(raw: str) -> str:
    value = raw.strip()
    if value.startswith("<") and ">" in value:
        return value[1:value.index(">")]
    return value.split(maxsplit=1)[0]


def _image_references(text: str) -> tuple[list[tuple[str, str]], list[str]]:
    """Return ``(alt, local target)`` pairs from Markdown and raw HTML images."""

    references = [
        (match.group(1), _link_target(match.group(2)))
        for match in MARKDOWN_IMAGE_LINK.finditer(text)
    ]
    errors: list[str] = []
    for tag_match in HTML_IMAGE_TAG.finditer(text):
        tag = tag_match.group(0)
        attributes = _html_attributes(tag)
        source = attributes.get("src")
        if source is None:
            errors.append("Raw HTML image is missing a quoted src attribute")
            continue
        if "alt" not in attributes:
            errors.append(f"Raw HTML image is missing an alt attribute: {source}")
        references.append((attributes.get("alt", ""), source.strip()))
    return references, errors


def _html_attributes(tag: str) -> dict[str, str]:
    attributes: dict[str, str] = {}
    for attribute in HTML_ATTRIBUTE.finditer(tag):
        value = attribute.group("double")
        if value is None:
            value = attribute.group("single")
        attributes[attribute.group("name").lower()] = html.unescape(value)
    return attributes


def _validate_image_styles(text: str) -> list[str]:
    errors: list[str] = []
    for tag_match in HTML_IMAGE_TAG.finditer(text):
        attributes = _html_attributes(tag_match.group(0))
        style = attributes.get("style", "")
        if IMAGE_BACKGROUND_STYLE.search(style):
            source = attributes.get("src", "(missing src)")
            errors.append(
                "Image CSS must not paint a rectangular background behind a transparent "
                f"visual: {source}; preserve contrast inside the asset with source-native "
                "backing shapes or a tightly localized underlay"
            )
    return errors


def _validate_image_sizing(text: str) -> list[str]:
    """Require explicit source-relative widths in learner-facing Markdown."""

    errors: list[str] = []
    for match in MARKDOWN_IMAGE_LINK.finditer(text):
        target = _link_target(match.group(2))
        errors.append(
            "Lecture visual must preserve its source-relative slide size with a raw HTML "
            f'<img> tag and an explicit percentage width: {target}'
        )
    for tag_match in HTML_IMAGE_TAG.finditer(text):
        attributes = _html_attributes(tag_match.group(0))
        source = attributes.get("src", "(missing src)")
        width = attributes.get("width")
        match = SOURCE_RELATIVE_WIDTH.fullmatch(width or "")
        if match is None:
            errors.append(
                "Raw HTML lecture image must have an explicit percentage width that "
                f"preserves its size relative to the source slide: {source}"
            )
            continue
        numeric_width = float(match.group(1))
        if not 0 < numeric_width <= 100:
            errors.append(
                f"Raw HTML lecture image width must be greater than 0% and at most 100%: {source}"
            )
    return errors


def _plain_heading_title(value: str) -> str:
    """Return the visible heading text used for a TOC label and anchor."""
    value = re.sub(r"!\[([^]]*)\]\([^)]+\)", r"\1", value)
    value = re.sub(r"\[([^]]+)\]\([^)]+\)", r"\1", value)
    value = re.sub(r"<[^>]+>", "", value)
    value = re.sub(r"[*_`~]", "", value)
    return html.unescape(value).strip()


def _github_heading_slug(title: str, seen: dict[str, int]) -> str:
    """Generate the GitHub-style fragment used by common Markdown renderers."""
    base = "".join(
        character
        for character in title.lower()
        if (
            character in {" ", "-"}
            or character.isalnum()
            or unicodedata.category(character) in {"Mn", "Mc", "Pc"}
        )
    )
    base = re.sub(r"[ \t]+", "-", base.strip())
    duplicate_index = seen.get(base, 0)
    seen[base] = duplicate_index + 1
    return base if duplicate_index == 0 else f"{base}-{duplicate_index}"


def _validate_table_of_contents(prose: str) -> tuple[list[str], int]:
    errors: list[str] = []
    headings = []
    seen_slugs: dict[str, int] = {}
    for match in MARKDOWN_HEADING.finditer(prose):
        level = len(match.group(1))
        title = _plain_heading_title(match.group(2))
        headings.append({
            "level": level,
            "title": title,
            "slug": _github_heading_slug(title, seen_slugs),
            "start": match.start(),
            "end": match.end(),
        })

    toc_headings = [
        heading
        for heading in headings
        if heading["level"] == 2 and heading["title"] == "Table of Contents"
    ]
    if not toc_headings:
        return [
            "Missing required ## Table of Contents after the title/opening paragraph"
        ], 0
    if len(toc_headings) > 1:
        errors.append("Use exactly one ## Table of Contents section")
    toc = toc_headings[0]

    title_headings = [heading for heading in headings if heading["level"] == 1]
    if len(title_headings) != 1:
        errors.append("Use exactly one # lecture title before the Table of Contents")
    elif title_headings[0]["start"] > toc["start"]:
        errors.append("Place the # lecture title before ## Table of Contents")
    else:
        introduction = prose[title_headings[0]["end"]:toc["start"]].strip()
        introduction_blocks = [
            block for block in re.split(r"\n[ \t]*\n", introduction) if block.strip()
        ]
        if len(introduction_blocks) > 1:
            errors.append(
                "Place ## Table of Contents immediately after the title or its single "
                "opening paragraph"
            )

    earlier_content_heading = next(
        (
            heading
            for heading in headings
            if heading["level"] in {2, 3}
            and heading["title"] != "Table of Contents"
            and heading["start"] < toc["start"]
        ),
        None,
    )
    if earlier_content_heading:
        errors.append(
            "Place ## Table of Contents before the first content section, "
            "immediately after the title/opening paragraph"
        )

    next_heading = next(
        (heading for heading in headings if heading["start"] > toc["start"]),
        None,
    )
    toc_end = next_heading["start"] if next_heading else len(prose)
    toc_body = prose[toc["end"]:toc_end]
    entries = [
        {
            "indent": len(match.group(1).replace("\t", "  ")),
            "title": _plain_heading_title(match.group(2)),
            "slug": match.group(3),
        }
        for match in TOC_LIST_ITEM.finditer(toc_body)
    ]
    non_list_content = TOC_LIST_ITEM.sub("", toc_body).strip()
    if non_list_content:
        errors.append("Table of Contents must contain only a nested Markdown link list")

    expected = [
        heading
        for heading in headings
        if heading["level"] in {2, 3} and heading["title"] != "Table of Contents"
    ]
    if not expected:
        errors.append("Table of Contents requires at least one ## content section")
    actual_pairs = [(entry["title"], entry["slug"]) for entry in entries]
    expected_pairs = [(heading["title"], heading["slug"]) for heading in expected]
    if actual_pairs != expected_pairs:
        errors.append(
            "Table of Contents links must match every ## and ### content heading "
            "exactly, in document order, using GitHub-style anchors"
        )
    elif any(
        (heading["level"] == 2 and entry["indent"] != 0)
        or (heading["level"] == 3 and entry["indent"] < 2)
        for heading, entry in zip(expected, entries)
    ):
        errors.append("Nest ### subsection links under their ## section links")

    return errors, len(entries)


def _normalize_asset_allowlist(
    values: Iterable[str],
    *,
    assets_dir: Path,
    label: str,
) -> tuple[set[str], list[str]]:
    normalized: set[str] = set()
    errors: list[str] = []
    for value in values:
        raw = str(value).strip()
        candidate = Path(raw)
        if not raw or candidate.is_absolute() or ".." in candidate.parts:
            errors.append(
                f"{label} asset must be a path relative to {assets_dir.name}/: {value}"
            )
            continue
        normalized.add(candidate.as_posix())
    return normalized, errors


def _source_narrative_text(text: str) -> str:
    """Return teaching text from extracted speaker notes without export scaffolding."""
    text = SOURCE_PREVIEW_BLOCK.sub("", text)
    text = HTML_COMMENT.sub("", text)
    text = re.sub(r"(?m)^#{1,6}[ \t]+.*$", "", text)
    text = re.sub(r"(?i)_No speaker notes\._", "", text)
    text = text.replace("<.>", "")
    text = re.sub(
        r"(?i)\[(?:DIRECT TO CAMERA|DTC\??|PAUSE|CLICK)\]",
        "",
        text,
    )
    return text


def _source_narrative_words(text: str) -> list[str]:
    """Return words taught in extracted speaker notes, excluding export scaffolding."""
    return CONTENT_WORD.findall(_source_narrative_text(text))


def _final_narrative_text(text: str) -> str:
    """Return learner-facing prose without navigation and media markup."""
    text = re.sub(
        r"(?ms)^##[ \t]+Table of Contents[ \t]*$.*?(?=^##[ \t]+|\Z)",
        "",
        text,
    )
    text = FENCED_CODE.sub("", text)
    text = HTML_IMAGE_TAG.sub("", text)
    text = MARKDOWN_IMAGE_LINK.sub("", text)
    text = HTML_COMMENT.sub("", text)
    text = re.sub(r"(?m)^#{1,6}[ \t]+.*$", "", text)
    return text


def _final_narrative_words(text: str) -> list[str]:
    """Return learner-facing prose words, excluding navigation and media markup."""
    return CONTENT_WORD.findall(_final_narrative_text(text))


def _source_note_sections(text: str) -> dict[int, str]:
    """Return the raw extracted speaker-note section for each marked source slide."""
    matches = list(SOURCE_SLIDE_MARKER.finditer(text))
    return {
        int(match.group(1)): text[match.end():matches[index + 1].start()]
        if index + 1 < len(matches)
        else text[match.end():]
        for index, match in enumerate(matches)
    }


def _normalized_detail_text(text: str) -> str:
    """Normalize source-detail phrases for conservative exact containment checks."""
    text = unicodedata.normalize("NFKC", html.unescape(text)).lower()
    text = re.sub(r"[^\w]+", " ", text, flags=re.UNICODE)
    return re.sub(r"\s+", " ", text).strip()


def _content_detail_entries(value: str) -> tuple[list[tuple[int, str]], list[str]]:
    """Parse ``slide: exact phrase`` entries separated by HTML line breaks."""
    stripped = value.strip(" `")
    if stripped.lower() in {"", "-", "—", "–", "n/a", "none"}:
        return [], []
    entries: list[tuple[int, str]] = []
    errors: list[str] = []
    for raw_entry in CONTENT_DETAIL_BREAK.split(value):
        raw_entry = raw_entry.strip()
        if not raw_entry:
            continue
        match = CONTENT_DETAIL_ENTRY.fullmatch(raw_entry)
        if not match:
            errors.append(raw_entry)
            continue
        phrase = match.group(2).strip(" `\"'")
        entries.append((int(match.group(1)), phrase))
    return entries, errors


def _parse_slide_set(value: str) -> set[int]:
    """Parse slide numbers and inclusive ranges from one ledger cell."""
    slides: set[int] = set()
    for match in CONTENT_SLIDE_NUMBER.finditer(value):
        token = match.group(0)
        parts = re.split(r"[–—-]", token)
        if len(parts) == 1:
            slides.add(int(parts[0]))
            continue
        start, end = (int(part.strip()) for part in parts)
        if start > end:
            raise ValueError(f"descending slide range: {token}")
        slides.update(range(start, end + 1))
    return slides


def _representative_slide_words(source_pptx: Path, slides: set[int]) -> tuple[int, list[str]]:
    """Return the text-richest slide in a visual family for repeat checking."""

    best_slide = 0
    best_words: list[str] = []
    with zipfile.ZipFile(source_pptx, "r") as archive:
        for slide in sorted(slides):
            try:
                root = ET.fromstring(archive.read(f"ppt/slides/slide{slide}.xml"))
            except (KeyError, ET.ParseError):
                continue
            words: list[str] = []
            for node in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"):
                words.extend(
                    word
                    for word in re.findall(r"[a-z0-9]+", (node.text or "").lower())
                    if not word.isdigit()
                )
            if len(words) > len(best_words):
                best_slide = slide
                best_words = words
    return best_slide, best_words


def _visual_repeat_text_similarity(
    source_pptx: Path,
    omitted_slides: set[int],
    retained_slides: set[int],
) -> tuple[float | None, int, int]:
    omitted_slide, omitted_words = _representative_slide_words(source_pptx, omitted_slides)
    retained_slide, retained_words = _representative_slide_words(source_pptx, retained_slides)
    if not omitted_words or not retained_words:
        return None, omitted_slide, retained_slide
    return (
        SequenceMatcher(None, omitted_words, retained_words, autojunk=False).ratio(),
        omitted_slide,
        retained_slide,
    )


def _find_ledger_header(
    lines: list[str],
    aliases: dict[str, tuple[str, ...]],
) -> tuple[int | None, dict[str, int]]:
    for index, line in enumerate(lines):
        cells = _split_visual_ledger_row(line)
        if not cells:
            continue
        normalized = [re.sub(r"[^a-z]+", " ", cell.lower()).strip() for cell in cells]
        columns: dict[str, int] = {}
        for key, choices in aliases.items():
            match = next(
                (
                    cell_index
                    for cell_index, value in enumerate(normalized)
                    if any(choice in value for choice in choices)
                ),
                None,
            )
            if match is not None:
                columns[key] = match
        if len(columns) == len(aliases):
            return index, columns
    return None, {}


def _validate_source_and_content(
    *,
    source_pptx: Path,
    source_notes_path: Path,
    content_ledger_path: Path,
    final_text: str,
    minimum_narrative_ratio: float,
    source_slides_spec: str,
) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    summary = {
        "source_slides": 0,
        "source_selected_slides": 0,
        "source_note_slides": 0,
        "content_ledger_rows": 0,
        "content_ledger_covered_slides": 0,
        "content_detail_slides": 0,
        "source_narrative_words": 0,
        "final_narrative_words": len(_final_narrative_words(final_text)),
        "narrative_ratio": 0.0,
    }
    source_pptx = Path(source_pptx)
    source_notes_path = Path(source_notes_path)
    content_ledger_path = Path(content_ledger_path)
    if not 0 < minimum_narrative_ratio <= 1:
        errors.append("--minimum-narrative-ratio must be greater than 0 and at most 1")
        return errors, warnings, summary
    if not source_pptx.exists():
        errors.append(f"Source PPTX not found: {source_pptx}")
    else:
        try:
            summary["source_slides"] = count_slides(source_pptx)
        except Exception as exc:
            errors.append(f"Cannot count slides in source PPTX {source_pptx}: {exc}")
    expected_markers: list[int] = []
    if summary["source_slides"]:
        try:
            expected_markers = parse_slide_range(
                source_slides_spec,
                summary["source_slides"],
            )
        except ValueError as exc:
            errors.append(f"Invalid --source-slides selection: {exc}")
        if not expected_markers:
            errors.append("--source-slides selects no slides from the source PPTX")
    summary["source_selected_slides"] = len(expected_markers)
    source_sections: dict[int, str] = {}
    if not source_notes_path.exists():
        errors.append(f"Source speaker notes not found: {source_notes_path}")
        source_text = ""
    else:
        source_text = source_notes_path.read_text(encoding="utf-8")
        source_markers = [int(value) for value in SOURCE_SLIDE_MARKER.findall(source_text)]
        summary["source_note_slides"] = len(source_markers)
        if source_markers != expected_markers:
            missing = sorted(set(expected_markers) - set(source_markers))
            duplicate = sorted(
                slide for slide in set(source_markers) if source_markers.count(slide) > 1
            )
            extra = sorted(set(source_markers) - set(expected_markers))
            details = []
            if missing:
                details.append("missing " + ", ".join(map(str, missing)))
            if duplicate:
                details.append("duplicate " + ", ".join(map(str, duplicate)))
            if extra:
                details.append("out of range " + ", ".join(map(str, extra)))
            if not details:
                details.append("markers are out of order")
            if expected_markers == list(range(1, summary["source_slides"] + 1)):
                expectation = f"be exactly slides 1 through {summary['source_slides']} in order"
            else:
                expectation = f"match --source-slides {source_slides_spec!r} in order"
            errors.append(
                f"Source speaker-note markers must {expectation} ({'; '.join(details)})"
            )
        source_sections = _source_note_sections(source_text)
        summary["source_narrative_words"] = len(_source_narrative_words(source_text))

    covered_slides: set[int] = set()
    detail_slides: set[int] = set()
    final_narrative = _normalized_detail_text(_final_narrative_text(final_text))
    if not content_ledger_path.exists():
        errors.append(f"Content coverage ledger not found: {content_ledger_path}")
    else:
        lines = content_ledger_path.read_text(encoding="utf-8").splitlines()
        header_index, columns = _find_ledger_header(
            lines,
            {
                "slides": ("source slide",),
                "details": ("source detail", "source anchor"),
                "destination": ("destination",),
                "disposition": ("disposition", "decision"),
                "reason": ("reason",),
            },
        )
        if header_index is None:
            errors.append(
                "Content coverage ledger must contain Source slide(s), Source details, "
                "Destination, Disposition, and Reason columns"
            )
        else:
            started = False
            for index in range(header_index + 1, len(lines)):
                cells = _split_visual_ledger_row(lines[index])
                if cells is None:
                    if started:
                        break
                    continue
                if all(re.fullmatch(r":?-{3,}:?", cell.replace(" ", "")) for cell in cells):
                    continue
                started = True
                if len(cells) <= max(columns.values()):
                    errors.append(f"Content ledger row {index + 1} has too few columns")
                    continue
                summary["content_ledger_rows"] += 1
                slide_cell = cells[columns["slides"]]
                detail_cell = cells[columns["details"]]
                destination = cells[columns["destination"]].strip(" `")
                disposition = cells[columns["disposition"]].strip(" `").lower()
                reason = cells[columns["reason"]].strip()
                try:
                    row_slides = _parse_slide_set(slide_cell)
                except ValueError as exc:
                    errors.append(f"Content ledger row {index + 1} has {exc}")
                    continue
                if not row_slides:
                    errors.append(f"Content ledger row {index + 1} has no source slides")
                covered_slides.update(row_slides)
                if disposition not in {"retain", "merge", "omit"}:
                    errors.append(
                        f"Content ledger row {index + 1} has invalid disposition: "
                        f"{disposition or '(blank)'}"
                    )
                if disposition in {"retain", "merge"} and destination.lower() in {
                    "", "-", "—", "–", "n/a", "none",
                }:
                    errors.append(
                        f"Content ledger row {index + 1} must name a destination for "
                        f"{disposition}"
                    )
                if disposition in {"retain", "merge"}:
                    entries, malformed_entries = _content_detail_entries(detail_cell)
                    for malformed in malformed_entries:
                        errors.append(
                            f"Content ledger row {index + 1} has malformed source detail "
                            f"{malformed!r}; use '<slide>: <exact speaker-note phrase>' "
                            "entries separated by <br>"
                        )
                    entry_slides: set[int] = set()
                    for detail_slide, phrase in entries:
                        if detail_slide not in row_slides:
                            errors.append(
                                f"Content ledger row {index + 1} source detail slide "
                                f"{detail_slide} is outside its source-slide range"
                            )
                            continue
                        normalized_phrase = _normalized_detail_text(phrase)
                        phrase_words = CONTENT_WORD.findall(normalized_phrase)
                        if len(phrase_words) < 2 or not any(
                            len(word) >= 4 for word in phrase_words
                        ):
                            errors.append(
                                f"Content ledger row {index + 1} source detail for slide "
                                f"{detail_slide} is too generic: {phrase!r}"
                            )
                            continue
                        source_narrative = _normalized_detail_text(
                            _source_narrative_text(source_sections.get(detail_slide, ""))
                        )
                        if normalized_phrase not in source_narrative:
                            errors.append(
                                f"Content ledger row {index + 1} source detail for slide "
                                f"{detail_slide} is not an exact speaker-note phrase: {phrase!r}"
                            )
                            continue
                        entry_slides.add(detail_slide)
                        if normalized_phrase not in final_narrative:
                            errors.append(
                                f"Content ledger row {index + 1} verified source detail from "
                                f"slide {detail_slide} is missing from the final narrative: "
                                f"{phrase!r}"
                            )
                            continue
                        detail_slides.add(detail_slide)
                    expected_detail_slides = {
                        slide
                        for slide in row_slides
                        if _source_narrative_words(source_sections.get(slide, ""))
                    }
                    missing_detail_slides = sorted(expected_detail_slides - entry_slides)
                    if missing_detail_slides:
                        errors.append(
                            f"Content ledger row {index + 1} lacks an exact source-detail "
                            "anchor for retained speaker-note slide(s): "
                            + ", ".join(map(str, missing_detail_slides))
                        )
                if not reason:
                    errors.append(f"Content ledger row {index + 1} has no reason")
        expected_slides = set(expected_markers)
        summary["content_ledger_covered_slides"] = len(covered_slides & expected_slides)
        missing = sorted(expected_slides - covered_slides)
        extra = sorted(covered_slides - expected_slides)
        if missing:
            errors.append(
                "Content coverage ledger does not account for source slide(s): "
                + ", ".join(map(str, missing))
            )
        if extra:
            errors.append(
                "Content coverage ledger references out-of-range slide(s): "
                + ", ".join(map(str, extra))
            )
        required_detail_slides = {
            slide
            for slide in expected_markers
            if _source_narrative_words(source_sections.get(slide, ""))
        }
        missing_narrative_slides = sorted(required_detail_slides - detail_slides)
        if missing_narrative_slides:
            errors.append(
                "Content ledger and final notes omit substantive speaker narrative from "
                "source slide(s): "
                + ", ".join(map(str, missing_narrative_slides))
                + "; only slides with no narrative after stage-direction removal may be omitted"
            )
        summary["content_detail_slides"] = len(detail_slides)

    source_words = summary["source_narrative_words"]
    final_words = summary["final_narrative_words"]
    if source_words == 0:
        errors.append("Source speaker notes contain no narrative words")
    else:
        ratio = final_words / source_words
        summary["narrative_ratio"] = ratio
        if ratio < minimum_narrative_ratio:
            errors.append(
                "Learner-facing narrative is too short relative to the source speaker notes: "
                f"{final_words}/{source_words} words ({ratio:.1%}); required at least "
                f"{minimum_narrative_ratio:.1%}"
            )
        elif ratio < 1:
            warnings.append(
                "Learner-facing narrative remains shorter than the source speaker notes: "
                f"{final_words}/{source_words} words ({ratio:.1%}); review the content ledger "
                "for justified omissions"
            )
    return errors, warnings, summary


def _split_visual_ledger_row(line: str) -> list[str] | None:
    stripped = line.strip()
    if not stripped.startswith("|") or not stripped.endswith("|"):
        return None
    return [cell.strip() for cell in stripped[1:-1].split("|")]


def _validate_visual_ledger(
    visual_ledger_path: Path,
    *,
    linked_files: set[Path],
    expected_slides: set[int] | None = None,
    source_pptx: Path | None = None,
) -> tuple[list[str], list[str], dict[str, int]]:
    errors: list[str] = []
    warnings: list[str] = []
    summary = {
        "rows": 0,
        "kept": 0,
        "omitted": 0,
        "retry": 0,
        "covered_slides": 0,
    }
    visual_ledger_path = Path(visual_ledger_path)
    if not visual_ledger_path.exists():
        return [f"Visual coverage ledger not found: {visual_ledger_path}"], warnings, summary

    lines = visual_ledger_path.read_text(encoding="utf-8").splitlines()
    header_index, columns = _find_ledger_header(
        lines,
        {
            "claim": ("teaching claim", "prose section", "concept"),
            "slides": ("source slide", "build family", "source family"),
            "candidate": ("candidate", "visual content"),
            "disposition": ("disposition", "decision"),
            "reason": ("reason",),
        },
    )
    if header_index is None:
        return [
            "Visual coverage ledger must contain Teaching claim, Source slide(s) / "
            "build family, Candidate visual, Disposition, and Reason / QA result columns"
        ], warnings, summary

    kept_assets: set[str] = set()
    kept_asset_slides: dict[str, set[int]] = {}
    exact_repeat_rows: list[tuple[int, set[int], str]] = []
    covered_slides: set[int] = set()
    started = False
    for index in range(header_index + 1, len(lines)):
        cells = _split_visual_ledger_row(lines[index])
        if cells is None:
            if started:
                break
            continue
        if all(re.fullmatch(r":?-{3,}:?", cell.replace(" ", "")) for cell in cells):
            continue
        started = True
        if len(cells) <= max(columns.values()):
            errors.append(f"Visual ledger row {index + 1} has too few columns")
            continue

        claim = cells[columns["claim"]].strip()
        slide_cell = cells[columns["slides"]].strip()
        candidate = cells[columns["candidate"]].strip()
        disposition = cells[columns["disposition"]].strip(" `").lower()
        reason = cells[columns["reason"]].strip()
        summary["rows"] += 1
        if not claim:
            errors.append(f"Visual ledger row {index + 1} has no teaching claim")
        try:
            row_slides = _parse_slide_set(slide_cell)
        except ValueError as exc:
            errors.append(f"Visual ledger row {index + 1} has {exc}")
            row_slides = set()
        if not row_slides:
            errors.append(f"Visual ledger row {index + 1} has no source slides")
        covered_slides.update(row_slides)
        if not candidate:
            errors.append(f"Visual ledger row {index + 1} has no candidate visual")
        if not reason:
            errors.append(f"Visual ledger row {index + 1} has no reason or QA result")
        if disposition not in {"keep", "omit", "retry"}:
            errors.append(
                f"Visual ledger row {index + 1} has invalid disposition: {disposition or '(blank)'}"
            )
            continue
        if disposition == "keep":
            summary["kept"] += 1
            row_assets = set(VISUAL_LEDGER_MEDIA.findall(" ".join(cells)))
            if not row_assets:
                errors.append(
                    f"Visual ledger keep row {index + 1} must record its final asset filename"
                )
            kept_assets.update(row_assets)
            for asset in row_assets:
                kept_asset_slides.setdefault(asset, set()).update(row_slides)
            if (
                VISUAL_LEDGER_UNRESOLVED_DISCARD.search(reason)
                and not VISUAL_LEDGER_RESOLVED_REEXPORT.search(reason)
            ):
                errors.append(
                    f"Visual ledger keep row {index + 1} admits that part of the teaching "
                    "visual was discarded because of an unresolved technical failure; "
                    "split it into a retry and resolve the source-faithful asset"
                )
            if (
                len(row_slides) > 1
                and VISUAL_LEDGER_PROGRESSIVE.search(slide_cell)
                and len(row_assets) == 1
                and not VISUAL_LEDGER_EXACT_REPEAT.search(reason)
                and not VISUAL_LEDGER_NO_DISTINCT_EARLIER_STATE.search(reason)
            ):
                errors.append(
                    f"Visual ledger keep row {index + 1} collapses a progressive family "
                    "to one asset without confirming that no earlier or intermediate state "
                    "teaches a distinct case, contrast, error, result, or referenced step"
                )
        elif disposition == "retry":
            summary["retry"] += 1
            errors.append(
                f"Visual ledger row {index + 1} remains retry; resolve it before delivery"
            )
        else:
            summary["omitted"] += 1
            if VISUAL_LEDGER_EXACT_REPEAT.search(reason):
                exact_repeat_rows.append((index + 1, row_slides, reason))
            if VISUAL_LEDGER_RENDER_FAILURE.search(reason):
                errors.append(
                    f"Visual ledger omit row {index + 1} cites a rendering or extraction failure; "
                    "keep it as retry and resolve it through the fidelity escalation"
                )
            if (
                VISUAL_LEDGER_UNIQUE_VISUAL_ADMISSION.search(reason)
                and VISUAL_LEDGER_TEXT_SUBSTITUTE.search(reason)
                and not _has_exact_retained_visual_repeat(reason)
            ):
                errors.append(
                    f"Visual ledger omit row {index + 1} admits that a unique instructional "
                    "visual was replaced by text or a different visual; keep the source visual "
                    "as retry until a source-faithful asset passes QA"
                )
            visual_descriptor = f"{claim} {candidate}"
            if (
                VISUAL_LEDGER_HIGH_RISK.search(visual_descriptor)
                and VISUAL_LEDGER_TEXT_SUBSTITUTE.search(reason)
            ):
                if not VISUAL_LEDGER_NO_SPATIAL.search(reason):
                    errors.append(
                        f"Visual ledger omit row {index + 1} replaces a diagrammatic candidate "
                        "with text without stating why there is no instructional spatial "
                        "relationship"
                    )
                elif not _has_exact_retained_visual_repeat(reason):
                    errors.append(
                        f"Visual ledger omit row {index + 1} replaces a non-duplicate "
                        "diagrammatic candidate with text; a no-spatial justification is valid "
                        "only for an exact or near-exact repetition of another retained visual "
                        "asset; Markdown, prose, tables, equations, and lists do not qualify"
                    )

    for row_number, omitted_slides, reason in exact_repeat_rows:
        named_assets = set(VISUAL_LEDGER_MEDIA.findall(reason))
        retained_matches = sorted(named_assets & set(kept_asset_slides))
        if not retained_matches:
            errors.append(
                f"Visual ledger omit row {row_number} claims an exact repeat but does not "
                "name a retained visual asset from a keep row"
            )
            continue
        if source_pptx is None or not Path(source_pptx).exists():
            continue
        retained_asset = retained_matches[0]
        similarity, omitted_slide, retained_slide = _visual_repeat_text_similarity(
            Path(source_pptx),
            omitted_slides,
            kept_asset_slides[retained_asset],
        )
        if similarity is not None and similarity < 0.55:
            errors.append(
                f"Visual ledger omit row {row_number} claims an exact repeat of "
                f"{retained_asset}, but representative source slides {omitted_slide} and "
                f"{retained_slide} have different labels or worked examples "
                f"(text similarity {similarity:.1%}); retain both visuals"
            )

    if summary["rows"] == 0:
        errors.append("Visual coverage ledger contains no candidate rows")

    if expected_slides is None:
        summary["covered_slides"] = len(covered_slides)
    else:
        summary["covered_slides"] = len(covered_slides & expected_slides)
        missing = sorted(expected_slides - covered_slides)
        extra = sorted(covered_slides - expected_slides)
        if missing:
            errors.append(
                "Visual coverage ledger does not account for source slide(s): "
                + ", ".join(map(str, missing))
            )
        if extra:
            errors.append(
                "Visual coverage ledger references out-of-range slide(s): "
                + ", ".join(map(str, extra))
            )

    linked_assets = {path.name for path in linked_files}
    for asset in sorted(kept_assets - linked_assets):
        errors.append(f"Visual ledger keep asset is not linked from the Markdown: {asset}")
    for asset in sorted(linked_assets - kept_assets):
        errors.append(f"Linked Markdown asset has no visual ledger keep row: {asset}")
    return errors, warnings, summary


def _file_evidence(path: Path | None, *, include_text: bool = False) -> dict | None:
    if path is None:
        return None
    path = Path(path)
    evidence = {"path": str(path), "exists": path.exists()}
    if not path.exists() or not path.is_file():
        return evidence
    evidence["sha256"] = sha256_file(path)
    if include_text:
        evidence["text"] = path.read_text(encoding="utf-8")
    return evidence


def validate_lecture_notes(
    markdown_path: Path,
    assets_dir: Path,
    *,
    strict_transparency: bool = False,
    allowed_opaque: Iterable[str] = (),
    allowed_canvas: Iterable[str] = (),
    visual_ledger_path: Path | None = None,
    source_pptx: Path | None = None,
    source_notes_path: Path | None = None,
    content_ledger_path: Path | None = None,
    minimum_narrative_ratio: float = 0.95,
    source_slides_spec: str = "all",
) -> dict:
    markdown_path = Path(markdown_path)
    assets_dir = Path(assets_dir)
    errors: list[str] = []
    warnings: list[str] = []
    linked_files: set[Path] = set()
    opaque_files: set[Path] = set()
    canvas_files: set[Path] = set()
    canvas_details: dict[str, dict] = {}
    light_background_files: set[Path] = set()
    light_background_details: dict[str, dict] = {}
    visual_ledger_summary = {
        "rows": 0,
        "kept": 0,
        "omitted": 0,
        "retry": 0,
        "covered_slides": 0,
    }
    source_summary = {
        "source_slides": 0,
        "source_selected_slides": 0,
        "source_note_slides": 0,
        "content_ledger_rows": 0,
        "content_ledger_covered_slides": 0,
        "content_detail_slides": 0,
        "source_narrative_words": 0,
        "final_narrative_words": 0,
        "narrative_ratio": 0.0,
    }
    allowed_opaque_paths, allowlist_errors = _normalize_asset_allowlist(
        allowed_opaque,
        assets_dir=assets_dir,
        label="Allowed opaque",
    )
    errors.extend(allowlist_errors)
    allowed_canvas_paths, allowlist_errors = _normalize_asset_allowlist(
        allowed_canvas,
        assets_dir=assets_dir,
        label="Allowed canvas",
    )
    errors.extend(allowlist_errors)
    if allowed_opaque_paths and not strict_transparency:
        errors.append("--allow-opaque requires --strict-transparency")
    if allowed_canvas_paths and not strict_transparency:
        errors.append("--allow-canvas requires --strict-transparency")

    if not markdown_path.exists():
        return {"errors": [f"Markdown file not found: {markdown_path}"], "warnings": [], "summary": {}}
    if not assets_dir.exists():
        errors.append(f"Assets directory not found: {assets_dir}")

    markdown_root = markdown_path.parent.resolve()
    assets_root = assets_dir.resolve()
    text = markdown_path.read_text(encoding="utf-8")
    prose = FENCED_CODE.sub("", text)
    toc_errors, toc_links = _validate_table_of_contents(prose)
    errors.extend(toc_errors)
    if NONSTANDARD_MATH_DELIMITER.search(prose):
        errors.append(
            "Use $...$ and $$...$$ for Markdown math, not \\(...\\) or \\[...\\]"
        )
    if SOURCE_PROVENANCE.search(prose):
        errors.append("Source-slide provenance remains; run finalize_lecture_notes.py")
    if SLIDE_HEADING.search(prose) or SOURCE_TITLE.search(prose):
        errors.append("Slide-by-slide source structure remains; organize the final notes by concept")
    image_references, image_reference_errors = _image_references(prose)
    errors.extend(image_reference_errors)
    errors.extend(_validate_image_styles(prose))
    errors.extend(_validate_image_sizing(prose))
    if not image_references:
        warnings.append("No lecture-note image links found")

    for raw_alt, raw_target in image_references:
        alt = html.unescape(raw_alt).strip()
        target = unquote(html.unescape(raw_target))
        if not alt:
            errors.append(f"Image link has empty alt text: {raw_target}")
        target_path = Path(target)
        if "slide-images" in target_path.parts or TEMPORARY_SLIDE_IMAGE.fullmatch(target_path.name):
            errors.append(
                f"Temporary full-slide reference leaked into final lecture notes: {raw_target}"
            )
        parsed = urlparse(target)
        if parsed.scheme or target.startswith("//"):
            errors.append(f"Image link must be local, not remote or data-based: {raw_target}")
            continue
        if Path(target).is_absolute():
            errors.append(f"Image link must be relative: {raw_target}")
            continue

        resolved = (markdown_root / target).resolve()
        try:
            resolved.relative_to(assets_root)
        except ValueError:
            errors.append(f"Image link points outside {assets_dir.name}/: {raw_target}")
            continue
        if resolved.suffix.lower() not in MARKDOWN_MEDIA:
            errors.append(f"Image format is not Markdown-safe: {raw_target}")
        if not resolved.exists():
            errors.append(f"Linked image does not exist: {raw_target}")
            continue
        linked_files.add(resolved)

        if resolved.suffix.lower() != ".svg":
            try:
                info = inspect_raster(resolved)
            except Exception as exc:
                errors.append(f"Cannot read linked image {raw_target}: {exc}")
                continue
            if not info["has_transparency"]:
                opaque_files.add(resolved)
            try:
                canvas_info = inspect_canvas_risk(resolved)
            except Exception as exc:
                errors.append(f"Cannot inspect linked image canvas {raw_target}: {exc}")
            else:
                relative_path = resolved.relative_to(assets_root).as_posix()
                canvas_details[relative_path] = canvas_info
                if canvas_info["likely_canvas"]:
                    canvas_files.add(resolved)
            try:
                light_info = inspect_light_background_risk(resolved)
            except Exception as exc:
                errors.append(f"Cannot inspect linked image on a white page {raw_target}: {exc}")
            else:
                relative_path = resolved.relative_to(assets_root).as_posix()
                light_background_details[relative_path] = light_info
                if light_info["likely_unreadable_on_white"]:
                    light_background_files.add(resolved)

    asset_files = {
        path.resolve()
        for path in assets_dir.iterdir()
        if path.is_file() and not path.name.startswith(".")
    } if assets_dir.exists() else set()
    unused = sorted(asset_files - linked_files)
    for path in unused:
        warnings.append(f"Unreferenced asset: {path.name}")
    allowed_opaque_used: set[str] = set()
    for path in sorted(opaque_files):
        relative_path = path.relative_to(assets_root).as_posix()
        if strict_transparency:
            if relative_path in allowed_opaque_paths:
                allowed_opaque_used.add(relative_path)
            else:
                errors.append(
                    "Opaque raster asset is not explicitly allowed in strict mode: "
                    f"{relative_path} (use --allow-opaque {relative_path} only for an "
                    "intrinsic screenshot, photo, or panel)"
                )
        else:
            warnings.append(
                "Opaque raster asset (inspect whether transparency is appropriate): "
                f"{path.name}"
            )
    if strict_transparency:
        for relative_path in sorted(allowed_opaque_paths - allowed_opaque_used):
            errors.append(
                f"Allowed opaque asset is not a linked opaque raster: {relative_path}"
            )

    allowed_canvas_used: set[str] = set()
    for path in sorted(canvas_files):
        relative_path = path.relative_to(assets_root).as_posix()
        if strict_transparency:
            canvas_info = canvas_details[relative_path]
            if canvas_info.get("strong_canvas") and relative_path not in allowed_opaque_paths:
                if relative_path in allowed_canvas_paths:
                    allowed_canvas_used.add(relative_path)
                errors.append(
                    "Raster strongly retains a flat slide canvas and cannot use "
                    f"--allow-canvas: {relative_path} (canvas score "
                    f"{canvas_info['canvas_score']:.1%}, flat area "
                    f"{canvas_info['largest_flat_area_fraction']:.1%}, clear pixels "
                    f"{canvas_info['clear_fraction']:.1%}); remove the canvas from the asset"
                )
            elif relative_path in allowed_canvas_paths or relative_path in allowed_opaque_paths:
                allowed_canvas_used.add(relative_path)
            else:
                score = canvas_info["canvas_score"]
                errors.append(
                    "Raster appears to retain a slide-sized opaque canvas: "
                    f"{relative_path} (canvas score {score:.1%}; transparent padding around "
                    "an opaque crop is not a transparent visual; use --allow-canvas only "
                    "for an intentional intrinsic panel)"
                )
        else:
            warnings.append(
                "Raster may retain a slide-sized opaque canvas: "
                f"{relative_path}"
            )
    if strict_transparency:
        for relative_path in sorted(allowed_canvas_paths - allowed_canvas_used):
            errors.append(
                f"Allowed canvas asset is not a linked likely-canvas raster: {relative_path}"
            )

    for path in sorted(light_background_files):
        relative_path = path.relative_to(assets_root).as_posix()
        detail = light_background_details[relative_path]
        message = (
            "Raster contains unsupported source-white foreground that disappears on the "
            f"required white page: {relative_path} "
            f"({detail['unsupported_light_pixels']} risky pixel(s)); regenerate it with "
            "prepare_lecture_asset.py so the transparent asset receives a tight contrast underlay"
        )
        if strict_transparency:
            errors.append(message)
        else:
            warnings.append(message)

    source_inputs = (source_pptx, source_notes_path, content_ledger_path)
    if any(value is not None for value in source_inputs):
        if not all(value is not None for value in source_inputs):
            errors.append(
                "Source completeness validation requires --source-pptx, --source-notes, "
                "and --content-ledger together"
            )
        else:
            source_errors, source_warnings, source_summary = _validate_source_and_content(
                source_pptx=Path(source_pptx),
                source_notes_path=Path(source_notes_path),
                content_ledger_path=Path(content_ledger_path),
                final_text=text,
                minimum_narrative_ratio=minimum_narrative_ratio,
                source_slides_spec=source_slides_spec,
            )
            errors.extend(source_errors)
            warnings.extend(source_warnings)

    expected_visual_slides: set[int] | None = None
    if source_summary["source_slides"]:
        try:
            expected_visual_slides = set(parse_slide_range(
                source_slides_spec,
                source_summary["source_slides"],
            ))
        except ValueError:
            # Source completeness validation already reports the invalid selection.
            pass

    if visual_ledger_path is not None:
        ledger_errors, ledger_warnings, visual_ledger_summary = _validate_visual_ledger(
            visual_ledger_path,
            linked_files=linked_files,
            expected_slides=expected_visual_slides,
            source_pptx=Path(source_pptx) if source_pptx is not None else None,
        )
        errors.extend(ledger_errors)
        warnings.extend(ledger_warnings)

    return {
        "errors": errors,
        "warnings": warnings,
        "summary": {
            "image_links": len(image_references),
            "linked_assets": len(linked_files),
            "unused_assets": len(unused),
            "opaque_rasters": len(opaque_files),
            "allowed_opaque_rasters": len(allowed_opaque_used),
            "likely_canvas_rasters": len(canvas_files),
            "allowed_canvas_rasters": len(allowed_canvas_used),
            "light_background_risk_rasters": len(light_background_files),
            "toc_links": toc_links,
            "visual_ledger_rows": visual_ledger_summary["rows"],
            "visual_ledger_kept": visual_ledger_summary["kept"],
            "visual_ledger_omitted": visual_ledger_summary["omitted"],
            "visual_ledger_retry": visual_ledger_summary["retry"],
            "visual_ledger_covered_slides": visual_ledger_summary["covered_slides"],
            **source_summary,
        },
        "details": {
            "canvas_checks": canvas_details,
            "light_background_checks": light_background_details,
            "inputs": {
                "source_pptx": _file_evidence(source_pptx),
                "source_notes": _file_evidence(source_notes_path),
                "content_ledger": _file_evidence(
                    content_ledger_path,
                    include_text=True,
                ),
                "visual_ledger": _file_evidence(
                    visual_ledger_path,
                    include_text=True,
                ),
            },
        },
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Validate Markdown lecture-note image links and assets.")
    parser.add_argument("markdown", help="Lecture-notes Markdown file")
    parser.add_argument(
        "--assets-dir",
        default=None,
        help="Assets folder (default: sibling lecture-notes-assets/)",
    )
    parser.add_argument(
        "--strict-transparency",
        action="store_true",
        help="Fail on every opaque raster that is not explicitly allowlisted",
    )
    parser.add_argument(
        "--allow-opaque",
        action="append",
        default=[],
        metavar="ASSET",
        help=(
            "Allow one intentional opaque raster, as a path relative to --assets-dir; "
            "repeat for additional screenshots, photos, or intrinsic panels"
        ),
    )
    parser.add_argument(
        "--allow-canvas",
        action="append",
        default=[],
        metavar="ASSET",
        help=(
            "Allow one intentional intrinsic panel that resembles a flat slide canvas, "
            "as a path relative to --assets-dir; repeat for additional panels"
        ),
    )
    parser.add_argument(
        "--visual-ledger",
        required=True,
        help="Scratch visual-coverage ledger used to justify every keep, omit, or retry decision",
    )
    parser.add_argument(
        "--source-pptx",
        required=True,
        help="Working source PPTX used to verify the complete slide count",
    )
    parser.add_argument(
        "--source-notes",
        required=True,
        help="Scratch speaker-notes Markdown extracted from every selected source slide",
    )
    parser.add_argument(
        "--source-slides",
        default="all",
        help="Slide selection represented by --source-notes and the content ledger (default: all)",
    )
    parser.add_argument(
        "--content-ledger",
        required=True,
        help="Scratch content-coverage ledger accounting for every selected source slide",
    )
    parser.add_argument(
        "--minimum-narrative-ratio",
        type=float,
        default=0.95,
        help="Minimum final/source narrative word ratio (default: 0.95)",
    )
    parser.add_argument(
        "--report-json",
        default=None,
        help="Optional path for the complete machine-readable validation report",
    )
    args = parser.parse_args()

    markdown = Path(args.markdown)
    assets_dir = Path(args.assets_dir) if args.assets_dir else markdown.parent / "lecture-notes-assets"
    result = validate_lecture_notes(
        markdown,
        assets_dir,
        strict_transparency=args.strict_transparency,
        allowed_opaque=args.allow_opaque,
        allowed_canvas=args.allow_canvas,
        visual_ledger_path=Path(args.visual_ledger),
        source_pptx=Path(args.source_pptx),
        source_notes_path=Path(args.source_notes),
        content_ledger_path=Path(args.content_ledger),
        minimum_narrative_ratio=args.minimum_narrative_ratio,
        source_slides_spec=args.source_slides,
    )
    if args.report_json:
        report_path = Path(args.report_json)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
    for message in result["errors"]:
        print(f"ERROR: {message}", file=sys.stderr)
    for message in result["warnings"]:
        print(f"WARNING: {message}")
    summary = result["summary"]
    if summary:
        print(
            f"Checked {summary['image_links']} image link(s): "
            f"{summary['linked_assets']} linked asset(s), "
            f"{summary['unused_assets']} unused, "
            f"{summary['opaque_rasters']} opaque raster(s), "
            f"{summary['allowed_opaque_rasters']} explicitly allowed, "
            f"{summary['likely_canvas_rasters']} likely canvas raster(s), "
            f"{summary['allowed_canvas_rasters']} explicitly allowed, "
            f"{summary['light_background_risk_rasters']} light-page contrast risk(s), "
            f"{summary['toc_links']} TOC link(s), "
            f"{summary['visual_ledger_rows']} visual-ledger row(s) "
            f"({summary['visual_ledger_kept']} keep, "
            f"{summary['visual_ledger_omitted']} omit, "
            f"{summary['visual_ledger_retry']} retry) covering "
            f"{summary['visual_ledger_covered_slides']} source slide(s), "
            f"{summary['source_note_slides']}/{summary['source_selected_slides']} "
            f"source-note slide(s) selected from a {summary['source_slides']}-slide deck, "
            f"{summary['content_ledger_covered_slides']}/{summary['source_selected_slides']} "
            f"content-ledger slide(s), {summary['content_detail_slides']} verified "
            f"source-detail slide(s), and {summary['final_narrative_words']}/"
            f"{summary['source_narrative_words']} narrative words "
            f"({summary['narrative_ratio']:.1%})."
        )
    if args.report_json:
        print(f"Validation report: {Path(args.report_json)}")
    if result["errors"]:
        sys.exit(1)
    print("Lecture notes validation passed.")


if __name__ == "__main__":
    main()
