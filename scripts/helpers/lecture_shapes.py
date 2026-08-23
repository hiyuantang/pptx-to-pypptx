"""Isolate selected native PowerPoint shapes for lecture-note assets."""

import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from helpers.pptx_utils import EMU_PER_INCH, count_slides, read_slide_size


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"

for prefix, namespace in (("p", P), ("a", A), ("r", R), ("mc", MC)):
    ET.register_namespace(prefix, namespace)
ET.register_namespace("", PKG_R)


_GROUP_TAG = f"{{{P}}}grpSp"
_ALTERNATE_CONTENT_TAG = f"{{{MC}}}AlternateContent"
_STRUCTURAL_TAGS = {f"{{{P}}}nvGrpSpPr", f"{{{P}}}grpSpPr"}
POWERPOINT_EXPORT_GROUP_NAME = "Lecture asset selection"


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


def _shape_inventory(sp_tree: ET.Element) -> dict[int, str]:
    inventory: dict[int, str] = {}
    for identity in sp_tree.findall(f".//{{{P}}}cNvPr"):
        try:
            shape_id = int(identity.get("id", ""))
        except ValueError:
            continue
        # The non-visual group root commonly uses ID 1 and is not selectable.
        if shape_id > 1:
            inventory.setdefault(shape_id, identity.get("name", ""))
    return inventory


def _filter_shape(element: ET.Element, selected: set[int]) -> bool:
    """Keep a selected shape, or the pruned ancestors of selected children."""
    identity = _shape_identity(element)
    if identity is not None and identity[0] in selected:
        return True

    if element.tag == _GROUP_TAG:
        kept_child = False
        for child in list(element):
            if child.tag in _STRUCTURAL_TAGS:
                continue
            if _filter_shape(child, selected):
                kept_child = True
            else:
                element.remove(child)
        return kept_child

    if element.tag == _ALTERNATE_CONTENT_TAG:
        # Choice/Fallback branches represent the same object. Keep the wrapper
        # intact when any representation contains a selected shape ID.
        descendant_ids = set()
        for identity in element.findall(f".//{{{P}}}cNvPr"):
            try:
                descendant_ids.add(int(identity.get("id", "")))
            except ValueError:
                continue
        return bool(descendant_ids & selected)

    return False


def _selection_group(
    shape_id: int,
    width_emu: int,
    height_emu: int,
    children: list[ET.Element],
) -> ET.Element:
    """Wrap selected objects in one full-slide-coordinate PowerPoint group."""
    group = ET.fromstring(
        f'''<p:grpSp xmlns:p="{P}" xmlns:a="{A}">
  <p:nvGrpSpPr>
    <p:cNvPr id="{shape_id}" name="{POWERPOINT_EXPORT_GROUP_NAME}"/>
    <p:cNvGrpSpPr/><p:nvPr/>
  </p:nvGrpSpPr>
  <p:grpSpPr><a:xfrm>
    <a:off x="0" y="0"/><a:ext cx="{width_emu}" cy="{height_emu}"/>
    <a:chOff x="0" y="0"/><a:chExt cx="{width_emu}" cy="{height_emu}"/>
  </a:xfrm></p:grpSpPr>
</p:grpSp>'''
    )
    group.extend(children)
    return group


def _single_slide_presentation(
    archive: zipfile.ZipFile,
    slide: int,
) -> tuple[bytes, bytes] | None:
    """Return presentation parts that reference only the selected source slide."""
    presentation_member = "ppt/presentation.xml"
    relationships_member = "ppt/_rels/presentation.xml.rels"
    try:
        presentation_root = ET.fromstring(archive.read(presentation_member))
        relationships_root = ET.fromstring(archive.read(relationships_member))
    except KeyError:
        return None

    target_name = f"slide{slide}.xml"
    target_relationship = None
    for relationship in relationships_root.findall(f"{{{PKG_R}}}Relationship"):
        if (
            relationship.get("Type", "").endswith("/slide")
            and Path(relationship.get("Target", "")).name == target_name
        ):
            target_relationship = relationship
            break
    if target_relationship is None:
        return None

    slide_list = presentation_root.find(f"{{{P}}}sldIdLst")
    if slide_list is None:
        return None
    target_id = target_relationship.get("Id")
    retained = False
    for slide_id in list(slide_list):
        if slide_id.get(f"{{{R}}}id") == target_id:
            retained = True
        else:
            slide_list.remove(slide_id)
    if not retained:
        return None

    for relationship in list(relationships_root):
        if (
            relationship.get("Type", "").endswith("/slide")
            and relationship.get("Id") != target_id
        ):
            relationships_root.remove(relationship)
    return (
        ET.tostring(presentation_root, encoding="utf-8", xml_declaration=True),
        ET.tostring(relationships_root, encoding="utf-8", xml_declaration=True),
    )


def isolate_slide_shapes(
    source: Path,
    slide: int,
    shape_ids: list[int],
    destination: Path,
) -> dict:
    """Write a scratch PPTX containing one group of selected objects on one slide.

    The rest of the package is copied verbatim so pictures, charts, fonts, and
    other relationships remain resolvable. The selected objects are wrapped in
    one full-slide-coordinate group for PowerPoint-native clipboard export. No
    matte, slide canvas, or substitute renderer is introduced.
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
            f"{shape_id} ({name or 'unnamed'})" for shape_id, name in sorted(inventory.items())
        )
        raise ValueError(
            f"Shape ID(s) not found on slide {slide}: {', '.join(map(str, missing))}. "
            f"Available: {available or 'none'}"
        )

    for child in list(sp_tree):
        if child.tag in _STRUCTURAL_TAGS:
            continue
        if not _filter_shape(child, selected):
            sp_tree.remove(child)

    selected_children = [
        child for child in list(sp_tree)
        if child.tag not in _STRUCTURAL_TAGS
    ]
    for child in selected_children:
        sp_tree.remove(child)

    slide_width, slide_height = read_slide_size(source)
    export_group = _selection_group(
        max(inventory, default=1) + 1,
        round(slide_width * EMU_PER_INCH),
        round(slide_height * EMU_PER_INCH),
        selected_children,
    )
    sp_tree.append(export_group)
    slide_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    destination.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(source, "r") as source_zip, zipfile.ZipFile(
        destination, "w"
    ) as destination_zip:
        single_slide_parts = _single_slide_presentation(source_zip, slide)
        for member in source_zip.infolist():
            if member.filename == slide_member:
                data = slide_xml
            elif single_slide_parts and member.filename == "ppt/presentation.xml":
                data = single_slide_parts[0]
            elif single_slide_parts and member.filename == "ppt/_rels/presentation.xml.rels":
                data = single_slide_parts[1]
            else:
                data = source_zip.read(member.filename)
            destination_zip.writestr(member, data)

    return {
        "slide": slide,
        "shape_ids": shape_ids,
        "shape_names": [inventory[shape_id] for shape_id in shape_ids],
        "export_shape_name": POWERPOINT_EXPORT_GROUP_NAME,
        "scratch_slide": 1 if single_slide_parts else slide,
    }
