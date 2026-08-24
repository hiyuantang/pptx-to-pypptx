"""Resolve PowerPoint shape IDs for native in-application selection."""

import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from helpers.pptx_utils import count_slides


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_STRUCTURAL_TAGS = {f"{{{P}}}nvGrpSpPr", f"{{{P}}}grpSpPr"}


def parse_shape_ids(value: str) -> list[int]:
    """Parse a comma-separated list of positive PowerPoint shape IDs."""
    result: list[int] = []
    seen: set[int] = set()
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            shape_id = int(part)
        except ValueError as exc:
            raise ValueError(f"Invalid shape ID: {part!r}") from exc
        if shape_id <= 0:
            raise ValueError("Shape IDs must be positive integers")
        if shape_id not in seen:
            result.append(shape_id)
            seen.add(shape_id)
    if not result:
        raise ValueError("Provide at least one shape ID")
    return result


def _shape_identity(element: ET.Element) -> tuple[int, str] | None:
    identity = element.find(f".//{{{P}}}cNvPr")
    if identity is None:
        return None
    try:
        shape_id = int(identity.get("id", ""))
    except ValueError:
        return None
    return shape_id, identity.get("name", "")


def _shape_box(element: ET.Element) -> tuple[int, int, int, int] | None:
    """Return a top-level shape's OOXML box as ``(x, y, width, height)``."""

    if element.tag == f"{{{P}}}grpSp":
        xfrm = element.find(f"{{{P}}}grpSpPr/{{{A}}}xfrm")
    elif element.tag == f"{{{P}}}graphicFrame":
        xfrm = element.find(f"{{{P}}}xfrm")
    else:
        xfrm = element.find(f"{{{P}}}spPr/{{{A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{A}}}off")
    ext = xfrm.find(f"{{{A}}}ext")
    if off is None or ext is None:
        return None
    try:
        return (
            int(off.get("x", "0")),
            int(off.get("y", "0")),
            int(ext.get("cx", "0")),
            int(ext.get("cy", "0")),
        )
    except ValueError:
        return None


def _shape_inventory(sp_tree: ET.Element) -> dict[int, dict]:
    """Return selectable top-level shape IDs and mechanical shape metadata."""
    inventory: dict[int, dict] = {}
    shape_index = 0
    for element in list(sp_tree):
        if element.tag in _STRUCTURAL_TAGS:
            continue
        shape_index += 1
        identity = _shape_identity(element)
        if identity is not None:
            shape_id, name = identity
            inventory.setdefault(
                shape_id,
                {
                    "name": name,
                    "index": shape_index,
                    "box": _shape_box(element),
                    "contains_text": any(
                        (node.text or "").strip()
                        for node in element.iter(f"{{{A}}}t")
                    ),
                },
            )
    return inventory


def _slide_size(archive: zipfile.ZipFile) -> tuple[int, int] | None:
    try:
        presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
    except (KeyError, ET.ParseError):
        return None
    size = presentation.find(f".//{{{P}}}sldSz")
    if size is None:
        return None
    try:
        return int(size.get("cx", "0")), int(size.get("cy", "0"))
    except ValueError:
        return None


def _selection_geometry(
    inventory: dict[int, dict],
    shape_ids: list[int],
    slide_size: tuple[int, int] | None,
) -> dict:
    boxes = [inventory[shape_id]["box"] for shape_id in shape_ids]
    boxes = [box for box in boxes if box is not None and box[2] > 0 and box[3] > 0]
    if not boxes or slide_size is None or min(slide_size) <= 0:
        return {}
    left = min(box[0] for box in boxes)
    top = min(box[1] for box in boxes)
    right = max(box[0] + box[2] for box in boxes)
    bottom = max(box[1] + box[3] for box in boxes)
    width_fraction = min(1.0, max(0.0, (right - left) / slide_size[0]))
    height_fraction = min(1.0, max(0.0, (bottom - top) / slide_size[1]))
    return {
        "source_box": [left, top, right - left, bottom - top],
        "source_width_fraction": width_fraction,
        "source_height_fraction": height_fraction,
        "recommended_width_percent": max(1, min(100, round(width_fraction * 100))),
    }


def resolve_slide_shape_selection(
    source: Path,
    slide: int,
    shape_ids: list[int],
) -> dict:
    """Identify selected top-level objects without changing or copying a deck.

    PowerPoint temporarily hides unselected objects only in memory, copies the
    requested visible selection, restores visibility, and closes without saving.
    The PPTX package is never rewritten.
    """
    source = Path(source)
    if not source.exists():
        raise FileNotFoundError(f"Target PPTX not found: {source}")
    total = count_slides(source)
    if not 1 <= slide <= total:
        raise ValueError(f"Slide {slide} is outside the deck's 1-{total} range")
    if not shape_ids:
        raise ValueError("Provide at least one shape ID")

    slide_member = f"ppt/slides/slide{slide}.xml"
    with zipfile.ZipFile(source, "r") as archive:
        try:
            root = ET.fromstring(archive.read(slide_member))
        except KeyError as exc:
            raise ValueError(f"PPTX is missing {slide_member}") from exc
        slide_size = _slide_size(archive)
    sp_tree = root.find(f".//{{{P}}}spTree")
    if sp_tree is None:
        raise ValueError(f"Slide {slide} has no shape tree")

    inventory = _shape_inventory(sp_tree)
    selected = set(shape_ids)
    missing = sorted(selected - set(inventory))
    if missing:
        available = ", ".join(
            f"{shape_id} ({item['name'] or 'unnamed'})"
            for shape_id, item in sorted(inventory.items())
        )
        raise ValueError(
            f"Top-level shape ID(s) not found on slide {slide}: "
            f"{', '.join(map(str, missing))}. Select the containing group ID when "
            "an object is nested. "
            f"Available: {available or 'none'}"
        )

    return {
        "slide": slide,
        "shape_ids": shape_ids,
        "shape_names": [inventory[shape_id]["name"] for shape_id in shape_ids],
        "selected_shape_indices": [
            inventory[shape_id]["index"] for shape_id in shape_ids
        ],
        "selected_top_level_shapes": len(shape_ids),
        "contains_text": any(
            inventory[shape_id]["contains_text"] for shape_id in shape_ids
        ),
        **_selection_geometry(inventory, shape_ids, slide_size),
    }
