#!/usr/bin/env python3
"""Prepare one Markdown-ready PNG from an image or PowerPoint shape selection."""

import argparse
import tempfile
from pathlib import Path

from PIL import Image, UnidentifiedImageError

from helpers.lecture_assets import (
    add_light_background_underlay,
    parse_hex_color,
    remove_edge_background,
    remove_large_flat_backdrop,
    trim_transparent,
)
from helpers.lecture_shapes import (
    parse_shape_ids,
    resolve_slide_shape_selection,
)
from helpers.powerpoint import export_powerpoint_selection
from helpers.pptx_utils import count_slides


def load_source_image(
    *,
    input_image: Path | None,
    target: Path | None,
    slide: int | None,
    shape_ids: list[int] | None,
) -> tuple[Image.Image, dict | None]:
    if input_image is not None:
        try:
            with Image.open(input_image) as image:
                if bool(getattr(image, "is_animated", False)):
                    raise ValueError("Animated images must be preserved as-is, not flattened by this helper")
                return image.convert("RGBA"), None
        except UnidentifiedImageError as exc:
            raise ValueError(f"Unsupported input image: {input_image}") from exc

    if target is None or slide is None:
        raise ValueError("A PPTX target requires --slide")
    total = count_slides(target)
    if not 1 <= slide <= total:
        raise ValueError(f"Slide {slide} is outside the deck's 1-{total} range")
    if not shape_ids:
        raise ValueError(
            "PPTX lecture assets require --shape-ids; select the exact native "
            "PowerPoint objects instead of rendering a slide region"
        )
    target = target.resolve()
    with tempfile.TemporaryDirectory() as tmpdir:
        rendered = Path(tmpdir) / "lecture-selection.png"
        selection_info = resolve_slide_shape_selection(target, slide, shape_ids)
        capture_method = export_powerpoint_selection(
            target,
            slide=selection_info["slide"],
            shape_indices=selection_info["selected_shape_indices"],
            output_png=rendered,
        )
        with Image.open(rendered) as image:
            result = image.convert("RGBA")
        selection_info["renderer"] = (
            "Microsoft PowerPoint native clipboard PNG"
            if capture_method == "clipboard-png"
            else "Microsoft PowerPoint native Save as Picture"
        )
    return result, selection_info


def prepare_asset(
    image: Image.Image,
    *,
    transparent: bool,
    background: tuple[int, int, int] | None,
    tolerance: int,
    trim: bool,
    padding: int,
) -> tuple[Image.Image, dict | None]:
    stats = None
    result = image.convert("RGBA")
    if transparent:
        result, stats = remove_edge_background(
            result,
            tolerance=tolerance,
            background=background,
        )
    if trim:
        result = trim_transparent(result, padding)
    return result, stats


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Prepare a Markdown-ready PNG from an existing image or selected native "
            "PowerPoint shapes."
        )
    )
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--input-image", help="Raster source image")
    source.add_argument("--target", help="Source PPTX to render")
    parser.add_argument("--slide", type=int, help="1-based slide number for --target")
    parser.add_argument(
        "--shape-ids",
        type=parse_shape_ids,
        help=(
            "Comma-separated top-level PowerPoint shape IDs to select on --slide. Keeps native "
            "shapes, arrows, text, pictures, and their relationships, copies the exact "
            "selection through Microsoft PowerPoint, and trims transparent exterior pixels"
        ),
    )
    parser.add_argument("--output", required=True, help="Output PNG")
    parser.add_argument(
        "--transparent",
        action="store_true",
        help="Remove only edge-connected pixels near a flat background color",
    )
    parser.add_argument("--background", help="Explicit background color as #RGB or #RRGGBB")
    parser.add_argument(
        "--remove-flat-backdrop",
        help=(
            "Remove a large connected flat-color rectangle embedded behind a cutout "
            "subject, using #RGB or #RRGGBB; inspect the result"
        ),
    )
    parser.add_argument(
        "--tolerance",
        type=int,
        default=12,
        help="Maximum per-channel background difference, 0-255 (default: 12)",
    )
    parser.add_argument("--trim", action="store_true", help="Trim transparent outer pixels")
    parser.add_argument("--padding", type=int, default=0, help="Transparent padding added after --trim")
    parser.add_argument("--overwrite", action="store_true", help="Replace an existing output file")
    args = parser.parse_args()

    input_image = Path(args.input_image) if args.input_image else None
    target = Path(args.target) if args.target else None
    output = Path(args.output)
    if input_image and (args.slide is not None or args.shape_ids):
        parser.error("--slide and --shape-ids apply only to --target")
    if target and args.slide is None:
        parser.error("--target requires --slide")
    if target and not args.shape_ids:
        parser.error("--target requires --shape-ids for PowerPoint-native export")
    if args.shape_ids and args.transparent:
        parser.error("--shape-ids reconstructs transparency automatically; omit --transparent")
    if args.shape_ids and args.background:
        parser.error("--background is not used with --shape-ids")
    if args.background and not args.transparent:
        parser.error("--background requires --transparent")
    if args.padding and not (args.trim or args.shape_ids):
        parser.error("--padding requires --trim")
    if output.suffix.lower() != ".png":
        parser.error("--output must end in .png")
    if output.exists() and not args.overwrite:
        raise FileExistsError(f"Output already exists: {output}")
    requested_background = parse_hex_color(args.background) if args.background else None
    flat_background = (
        parse_hex_color(args.remove_flat_backdrop)
        if args.remove_flat_backdrop
        else None
    )
    image, selection_info = load_source_image(
        input_image=input_image,
        target=target,
        slide=args.slide,
        shape_ids=args.shape_ids,
    )
    flat_stats = None
    if flat_background is not None:
        image, flat_stats = remove_large_flat_backdrop(
            image,
            background=flat_background,
            tolerance=args.tolerance,
        )
        if not flat_stats["removed_components"]:
            raise RuntimeError(
                "No qualifying flat backdrop was removed; verify the requested color "
                "instead of weakening the safeguard"
            )
    transparent = args.transparent
    trim = args.trim or bool(args.shape_ids)
    prepared, stats = prepare_asset(
        image,
        transparent=transparent,
        background=requested_background,
        tolerance=args.tolerance,
        trim=trim,
        padding=args.padding,
    )
    prepared, contrast_stats = add_light_background_underlay(prepared)
    if contrast_stats and not contrast_stats.get("resolved", True):
        raise RuntimeError(
            "Unable to protect all source-white foreground on the required white page: "
            f"{contrast_stats['remaining_light_pixels']} risky pixel(s) remain. Refine the "
            "PowerPoint shape selection and retry; do not repair the raster with a one-off "
            "image script."
        )
    output.parent.mkdir(parents=True, exist_ok=True)
    prepared.save(output, format="PNG")
    print(f"Wrote lecture asset to {output} ({prepared.width}×{prepared.height}px)")
    if selection_info:
        selected = ", ".join(
            f"{shape_id} ({name or 'unnamed'})"
            for shape_id, name in zip(
                selection_info["shape_ids"], selection_info["shape_names"]
            )
        )
        print(f"Selected slide {selection_info['slide']} shape(s): {selected}")
        if selection_info["renderer"].endswith("clipboard PNG"):
            print("Captured PowerPoint's native transparent PNG for the exact selection.")
        else:
            print(
                "Captured the exact selected object with PowerPoint's native "
                "Save as Picture path."
            )
        if "recommended_width_percent" in selection_info:
            width = selection_info["recommended_width_percent"]
            print(
                f"Source-relative notes width: {width}% of the slide; use an HTML "
                f'<img> tag with width="{width}%" in lecture-notes.md.'
            )
    if stats:
        print(
            f"Removed {stats['removed_fraction']:.1%} edge-connected background "
            f"using {stats['background']} at tolerance {stats['tolerance']}."
        )
    if flat_stats:
        print(
            f"Removed {flat_stats['removed_components']} large flat backdrop component(s) "
            f"({flat_stats['removed_fraction']:.1%} of captured pixels) using "
            f"{flat_stats['background']}."
        )
    if contrast_stats and contrast_stats["applied"]:
        print(
            "Added a tight light-page contrast underlay behind "
            f"{contrast_stats['source_light_pixels']} unsupported source-white pixel(s); "
            "the exterior remains transparent."
        )
        if contrast_stats.get("overlay_passes", 0):
            print(
                "Protected residual foreground inside a flattened PowerPoint group with "
                f"{contrast_stats['overlay_passes']} localized contrast-halo pass(es); "
                "the original source-light pixels remain unchanged."
            )
    print("Inspect the output visually before linking it from lecture notes.")


if __name__ == "__main__":
    main()
