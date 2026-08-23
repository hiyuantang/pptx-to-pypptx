"""Prepare a byte-identical PowerPoint copy for native shape selection."""

import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from helpers.pptx_utils import count_slides


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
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


def _shape_inventory(sp_tree: ET.Element) -> dict[int, tuple[str, int]]:
    """Return selectable top-level shape IDs with names and PowerPoint indexes."""
    inventory: dict[int, tuple[str, int]] = {}
    shape_index = 0
    for element in list(sp_tree):
        if element.tag in _STRUCTURAL_TAGS:
            continue
        shape_index += 1
        identity = _shape_identity(element)
        if identity is not None:
            shape_id, name = identity
            inventory.setdefault(shape_id, (name, shape_index))
    return inventory


def isolate_slide_shapes(
    source: Path,
    slide: int,
    shape_ids: list[int],
    destination: Path,
) -> dict:
    """Copy a deck unchanged and identify selected top-level slide objects.

    PowerPoint removes the unselected objects only in memory after opening the
    scratch copy. The package itself is never rewritten, so every relationship,
    feature wrapper, and presentation property remains exactly as PowerPoint
    authored it.
    """
    source = Path(source)
    destination = Path(destination)
    if not source.exists():
        raise FileNotFoundError(f"Target PPTX not found: {source}")
    if source.resolve() == destination.resolve():
        raise ValueError("Shape isolation destination must differ from the source PPTX")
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
    sp_tree = root.find(f".//{{{P}}}spTree")
    if sp_tree is None:
        raise ValueError(f"Slide {slide} has no shape tree")

    inventory = _shape_inventory(sp_tree)
    selected = set(shape_ids)
    missing = sorted(selected - set(inventory))
    if missing:
        available = ", ".join(
            f"{shape_id} ({name or 'unnamed'})"
            for shape_id, (name, _) in sorted(inventory.items())
        )
        raise ValueError(
            f"Top-level shape ID(s) not found on slide {slide}: "
            f"{', '.join(map(str, missing))}. Select the containing group ID when "
            "an object is nested. "
            f"Available: {available or 'none'}"
        )

    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)

    return {
        "slide": slide,
        "shape_ids": shape_ids,
        "shape_names": [inventory[shape_id][0] for shape_id in shape_ids],
        "selected_shape_indices": [inventory[shape_id][1] for shape_id in shape_ids],
        "selected_top_level_shapes": len(shape_ids),
        "scratch_slide": slide,
    }
