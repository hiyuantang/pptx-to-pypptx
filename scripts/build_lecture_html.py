#!/usr/bin/env python3
"""Build byte-embedded, white-background HTML from final lecture-note Markdown."""

from __future__ import annotations

import argparse
import base64
import html
import mimetypes
import re
import shutil
import subprocess
import tempfile
from pathlib import Path


HEADING = re.compile(r"(?m)^#[ \t]+(.+?)(?:[ \t]+#+)?[ \t]*$")
HTML_IMAGE_TAG = re.compile(
    r"""<img\b(?:[^>"']|"[^"]*"|'[^']*')*>""",
    re.IGNORECASE | re.DOTALL,
)
IMAGE_SRC_ATTRIBUTE = re.compile(
    r"""(?P<prefix>\bsrc\s*=\s*)(?P<quote>["'])(?P<src>[^"']+)(?P=quote)""",
    re.IGNORECASE | re.DOTALL,
)
IMAGE_DESCRIPTION = re.compile(
    r"<details\b(?=[^>]*\bclass=[\"'][^\"']*\bimage-description\b[^\"']*[\"'])"
    r"[^>]*>.*?<summary\b[^>]*>\s*Image description\s*</summary>.*?</details\s*>",
    re.IGNORECASE | re.DOTALL,
)
WHITE_STYLE = """<style>
  :root {
    color-scheme: only light;
    --bg: #ffffff;
    --panel: #f5f7f8;
    --text: #202528;
    --muted: #566168;
    --accent: #096b5c;
    --accent-2: #075c67;
    --line: #cbd3d7;
    --code: #eef1f2;
  }
  * { box-sizing: border-box; }
  html { background: #ffffff; }
  body {
    max-width: 940px;
    margin: 0 auto;
    padding: 3rem 2rem 5rem;
    background: #ffffff;
    color: var(--text);
    font-family: Inter, ui-sans-serif, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    font-size: 18px;
    line-height: 1.72;
  }
  h1, h2, h3 { line-height: 1.22; color: #15191b; }
  h1 { margin: 0 0 1rem; font-size: clamp(2.35rem, 7vw, 4.6rem); letter-spacing: -0.045em; }
  h2 { margin-top: 4rem; padding-top: 1rem; border-top: 1px solid var(--line); font-size: 2rem; }
  h3 { margin-top: 2.6rem; font-size: 1.4rem; color: var(--accent-2); }
  p, li { max-width: 78ch; }
  a { color: var(--accent); text-underline-offset: 0.16em; }
  blockquote {
    margin: 1.4rem 0;
    padding: 0.8rem 1.1rem;
    border-left: 4px solid var(--accent);
    background: var(--panel);
    color: var(--text);
  }
  code {
    padding: 0.12em 0.34em;
    border-radius: 0.3em;
    background: var(--code);
    color: #7a3f00;
  }
  table {
    width: 100%;
    margin: 1.5rem 0 2rem;
    border-collapse: collapse;
    background: #ffffff;
    font-size: 0.95rem;
  }
  th, td { padding: 0.72rem 0.8rem; border: 1px solid var(--line); vertical-align: top; }
  th { color: #ffffff; background: #293238; text-align: left; }
  img { filter: none; }
  details.image-description {
    max-width: 78ch;
    margin: -0.7rem 0 2rem;
    border: 1px solid var(--line);
    border-radius: 0.7rem;
    background: var(--panel);
    color: var(--text);
  }
  details.image-description > summary {
    cursor: pointer;
    padding: 0.65rem 0.9rem;
    color: var(--accent-2);
    font-weight: 650;
  }
  details.image-description[open] > summary { border-bottom: 1px solid var(--line); }
  details.image-description > :not(summary) { margin-left: 0.9rem; margin-right: 0.9rem; }
  details.image-description > :last-child { margin-bottom: 0.9rem; }
  .math { color: var(--text); }
  nav#TOC, #table-of-contents + ul {
    padding: 1.25rem 1.5rem;
    border: 1px solid var(--line);
    border-radius: 0.8rem;
    background: var(--panel);
  }
  @media (max-width: 700px) {
    body { padding: 2rem 1rem 4rem; font-size: 16px; }
    img { width: 100% !important; }
  }
  @media print {
    html, body { background: #ffffff; color: #000000; }
  }
</style>
"""


def _plain_title(markdown: str, fallback: str) -> str:
    match = HEADING.search(markdown)
    if match is None:
        return fallback
    value = re.sub(r"\[([^]]+)\]\([^)]+\)", r"\1", match.group(1))
    value = re.sub(r"[*_`~]", "", value)
    return html.unescape(re.sub(r"<[^>]+>", "", value)).strip() or fallback


def _run_pandoc(markdown: Path, *, title: str) -> str:
    pandoc = shutil.which("pandoc")
    if pandoc is None:
        raise RuntimeError("pandoc is required to build standalone lecture-note HTML")
    with tempfile.TemporaryDirectory() as tmpdir:
        root = Path(tmpdir)
        header = root / "white-lecture-style.html"
        rendered = root / "lecture-notes.html"
        header.write_text(WHITE_STYLE, encoding="utf-8")
        result = subprocess.run(
            [
                pandoc,
                str(markdown),
                "--from=gfm+tex_math_dollars",
                "--to=html5",
                "--standalone",
                "--mathml",
                "--metadata",
                f"pagetitle={title}",
                "--include-in-header",
                str(header),
                "--output",
                str(rendered),
            ],
            capture_output=True,
            text=True,
        )
        if result.returncode:
            detail = (result.stderr or result.stdout).strip()
            raise RuntimeError(f"pandoc failed: {detail or result.returncode}")
        return rendered.read_text(encoding="utf-8")


def _embed_assets(source: str, *, markdown: Path, assets_dir: Path) -> tuple[str, dict[str, bytes]]:
    markdown_root = markdown.parent.resolve()
    assets_root = assets_dir.resolve()
    embedded: dict[str, bytes] = {}

    def replace(tag_match: re.Match[str]) -> str:
        tag = re.sub(
            r"\sdata-asset=(?:\"[^\"]*\"|'[^']*')",
            "",
            tag_match.group(0),
            flags=re.IGNORECASE,
        )
        source_match = IMAGE_SRC_ATTRIBUTE.search(tag)
        if source_match is None:
            raise ValueError("Input HTML image is missing a quoted src attribute")
        raw_source = html.unescape(source_match.group("src"))
        if raw_source.startswith("data:"):
            raise ValueError("Input HTML unexpectedly contains an embedded image")
        candidate = (markdown_root / raw_source).resolve()
        try:
            relative = candidate.relative_to(assets_root)
        except ValueError as exc:
            raise ValueError(f"HTML image points outside {assets_dir.name}/: {raw_source}") from exc
        if not candidate.is_file():
            raise FileNotFoundError(f"HTML image does not exist: {raw_source}")
        name = relative.as_posix()
        payload = candidate.read_bytes()
        mime = mimetypes.guess_type(candidate.name)[0] or "application/octet-stream"
        encoded = base64.b64encode(payload).decode("ascii")
        embedded[name] = payload
        replacement = (
            source_match.group("prefix")
            + source_match.group("quote")
            + f"data:{mime};base64,{encoded}"
            + source_match.group("quote")
            + f' data-asset="{html.escape(name, quote=True)}"'
        )
        return tag[:source_match.start()] + replacement + tag[source_match.end():]

    return HTML_IMAGE_TAG.sub(replace, source), embedded


def _validate_expandable_image_descriptions(source: str) -> int:
    image_count = len(HTML_IMAGE_TAG.findall(source))
    description_count = len(IMAGE_DESCRIPTION.findall(source))
    if description_count != image_count:
        raise ValueError(
            "Standalone HTML requires one expandable Image description block per image: "
            f"images={image_count}, descriptions={description_count}"
        )
    return description_count


def build_lecture_html(markdown: Path, assets_dir: Path) -> tuple[str, int]:
    markdown = Path(markdown).resolve()
    assets_dir = Path(assets_dir).resolve()
    if not markdown.is_file():
        raise FileNotFoundError(f"Lecture-note Markdown not found: {markdown}")
    if not assets_dir.is_dir():
        raise FileNotFoundError(f"Lecture-note assets directory not found: {assets_dir}")
    markdown_text = markdown.read_text(encoding="utf-8")
    rendered = _run_pandoc(
        markdown,
        title=_plain_title(markdown_text, markdown.stem),
    )
    _validate_expandable_image_descriptions(rendered)
    embedded_html, embedded = _embed_assets(
        rendered,
        markdown=markdown,
        assets_dir=assets_dir,
    )
    expected = {
        path.relative_to(assets_dir).as_posix(): path.read_bytes()
        for path in assets_dir.rglob("*")
        if path.is_file() and not path.name.startswith(".")
    }
    if embedded.keys() != expected.keys():
        missing = sorted(expected.keys() - embedded.keys())
        extra = sorted(embedded.keys() - expected.keys())
        raise ValueError(f"HTML asset mismatch: missing={missing}, extra={extra}")
    for name, expected_bytes in expected.items():
        pattern = re.compile(
            r'src=["\']data:[^;]+;base64,([A-Za-z0-9+/=]+)["\']\s+data-asset=["\']'
            + re.escape(html.escape(name, quote=True))
            + r'["\']'
        )
        match = pattern.search(embedded_html)
        if match is None:
            raise ValueError(f"Embedded payload not found for {name}")
        if base64.b64decode(match.group(1), validate=True) != expected_bytes:
            raise ValueError(f"Embedded payload differs from final asset bytes: {name}")
    if "color-scheme: only light" not in embedded_html:
        raise ValueError("Standalone HTML is missing the required light-only color scheme")
    if not re.search(r"html\s*\{[^}]*background:\s*#ffffff", embedded_html, re.DOTALL):
        raise ValueError("Standalone HTML does not enforce a white page background")
    return embedded_html, len(embedded)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build white, self-contained HTML from final lecture-note Markdown."
    )
    parser.add_argument("markdown", help="Final lecture-notes Markdown")
    parser.add_argument(
        "--assets-dir",
        default=None,
        help="Assets folder (default: sibling lecture-notes-assets/)",
    )
    parser.add_argument("--output", default=None, help="Output HTML (default: Markdown path with .html)")
    parser.add_argument("--overwrite", action="store_true", help="Replace an existing output file")
    args = parser.parse_args()

    markdown = Path(args.markdown)
    assets_dir = Path(args.assets_dir) if args.assets_dir else markdown.parent / "lecture-notes-assets"
    output = Path(args.output) if args.output else markdown.with_suffix(".html")
    if output.exists() and not args.overwrite:
        raise FileExistsError(f"Output already exists: {output}")
    document, asset_count = build_lecture_html(markdown, assets_dir)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(document, encoding="utf-8")
    print(f"Wrote white standalone lecture notes to {output}")
    print(
        f"Embedded and byte-verified {asset_count} final asset(s) with expandable "
        "image descriptions."
    )


if __name__ == "__main__":
    main()
