"""Image inspection and conservative background-removal helpers."""

import hashlib
from collections import deque
from pathlib import Path

from PIL import Image, ImageChops, ImageFilter


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def inspect_raster(path: Path) -> dict:
    """Return Markdown-relevant raster metadata without changing the image."""
    with Image.open(path) as image:
        image.seek(0)
        rgba = image.convert("RGBA")
        alpha_min, alpha_max = rgba.getchannel("A").getextrema()
        return {
            "format": image.format,
            "width_px": image.width,
            "height_px": image.height,
            "mode": image.mode,
            "animated": bool(getattr(image, "is_animated", False)),
            "frame_count": int(getattr(image, "n_frames", 1)),
            "has_transparency": alpha_min < 255,
            "alpha_range": [alpha_min, alpha_max],
        }


def _light_neutral_visible_mask(
    image: Image.Image,
    *,
    light_threshold: int = 232,
    neutral_tolerance: int = 28,
) -> Image.Image:
    """Return visible source-light pixels that contrast repair must preserve."""

    rgba = image.convert("RGBA")
    red, green, blue, alpha = rgba.split()
    minimum = ImageChops.darker(ImageChops.darker(red, green), blue)
    maximum = ImageChops.lighter(ImageChops.lighter(red, green), blue)
    chroma = ImageChops.subtract(maximum, minimum)
    light = minimum.point(lambda value: 255 if value >= light_threshold else 0)
    neutral = chroma.point(lambda value: 255 if value <= neutral_tolerance else 0)
    visible = alpha.point(lambda value: 255 if value >= 48 else 0)
    return ImageChops.multiply(ImageChops.multiply(light, neutral), visible)


def _unsupported_light_foreground_mask(
    image: Image.Image,
    *,
    support_radius: int = 4,
    light_threshold: int = 232,
    neutral_tolerance: int = 28,
) -> Image.Image:
    """Return light neutral components that lack contrasting local backing.

    PowerPoint diagrams authored on a dark slide often contain white text and
    arrows directly over the slide background. Native copy correctly makes the
    slide exterior transparent, but those foreground pixels then disappear on
    a white notes page. Pixels over an actual shape remain locally opaque and
    are therefore left alone.
    """
    if support_radius < 1:
        raise ValueError("Support radius must be positive")
    rgba = image.convert("RGBA")
    red, green, blue, alpha = rgba.split()
    minimum = ImageChops.darker(ImageChops.darker(red, green), blue)
    maximum = ImageChops.lighter(ImageChops.lighter(red, green), blue)
    chroma = ImageChops.subtract(maximum, minimum)
    visible = alpha.point(lambda value: 255 if value >= 48 else 0)
    candidates = _light_neutral_visible_mask(
        rgba,
        light_threshold=light_threshold,
        neutral_tolerance=neutral_tolerance,
    )

    # A light component is safe when it has dense local backing, a sufficiently
    # dark outline around much of the component, or is a compact fill enclosed
    # by another shape. This avoids treating faint antialiasing as backing.
    dark = maximum.point(lambda value: 255 if value <= 188 else 0)
    colorful = chroma.point(lambda value: 255 if value >= 44 else 0)
    raw_support = ImageChops.multiply(ImageChops.lighter(dark, colorful), visible)
    moderate_dark = maximum.point(lambda value: 255 if value <= 228 else 0)
    moderate_raw_support = ImageChops.multiply(
        ImageChops.lighter(moderate_dark, colorful),
        visible,
    )
    strong_dark = maximum.point(lambda value: 255 if value <= 112 else 0)
    strong_support = ImageChops.multiply(strong_dark, visible)
    support = raw_support.filter(ImageFilter.MaxFilter(support_radius * 2 + 1))
    supported_candidates = ImageChops.multiply(candidates, support)
    moderate_support = moderate_raw_support.filter(
        ImageFilter.MaxFilter(support_radius * 2 + 1)
    )
    moderate_supported_candidates = ImageChops.multiply(candidates, moderate_support)

    width, height = candidates.size
    candidate_pixels = bytearray(candidates.tobytes())
    supported_pixels = bytearray(supported_candidates.tobytes())
    moderate_supported_pixels = bytearray(moderate_supported_candidates.tobytes())
    unseen = bytearray(1 if value else 0 for value in candidate_pixels)
    unsupported_pixels = bytearray(width * height)
    for start in range(width * height):
        if not unseen[start]:
            continue
        unseen[start] = 0
        queue = deque([start])
        component: list[int] = []
        has_support = False
        min_x = width
        min_y = height
        max_x = 0
        max_y = 0
        supported_count = 0
        while queue:
            index = queue.popleft()
            component.append(index)
            has_support = has_support or bool(supported_pixels[index])
            supported_count += bool(supported_pixels[index])
            x = index % width
            y = index // width
            min_x = min(min_x, x)
            min_y = min(min_y, y)
            max_x = max(max_x, x)
            max_y = max(max_y, y)
            for dy in (-1, 0, 1):
                neighbor_y = y + dy
                if not 0 <= neighbor_y < height:
                    continue
                row = neighbor_y * width
                for dx in (-1, 0, 1):
                    neighbor_x = x + dx
                    if dx == 0 and dy == 0 or not 0 <= neighbor_x < width:
                        continue
                    neighbor = row + neighbor_x
                    if unseen[neighbor]:
                        unseen[neighbor] = 0
                        queue.append(neighbor)

        if has_support:
            component_width = max_x - min_x + 1
            component_height = max_y - min_y + 1
            expanded = (
                max(0, min_x - support_radius),
                max(0, min_y - support_radius),
                min(width, max_x + support_radius + 1),
                min(height, max_y + support_radius + 1),
            )
            expanded_area = (expanded[2] - expanded[0]) * (expanded[3] - expanded[1])
            support_pixels_nearby = raw_support.crop(expanded).histogram()[255]
            support_density = support_pixels_nearby / expanded_area
            supported_fraction = supported_count / len(component)
            strong_support_pixels = strong_support.crop(expanded).histogram()[255]
            strong_support_density = strong_support_pixels / expanded_area
            component_density = len(component) / (component_width * component_height)
            strong_outline = (
                strong_support_density >= 0.04
                and supported_fraction >= 0.30
            )

            def support_density_in(box: tuple[int, int, int, int]) -> float:
                box_width = box[2] - box[0]
                box_height = box[3] - box[1]
                if box_width <= 0 or box_height <= 0:
                    return 0.0
                pixels = raw_support.crop(box).histogram()[255]
                return pixels / (box_width * box_height)

            side_support = (
                support_density_in((expanded[0], expanded[1], expanded[2], min_y)),
                support_density_in((expanded[0], max_y + 1, expanded[2], expanded[3])),
                support_density_in((expanded[0], min_y, min_x, max_y + 1)),
                support_density_in((max_x + 1, min_y, expanded[2], max_y + 1)),
            )
            boundary_count = 0
            supported_boundary_count = 0
            for index in component:
                x = index % width
                y = index // width
                neighbors = []
                if x > 0:
                    neighbors.append(index - 1)
                if x + 1 < width:
                    neighbors.append(index + 1)
                if y > 0:
                    neighbors.append(index - width)
                if y + 1 < height:
                    neighbors.append(index + width)
                if len(neighbors) < 4 or any(not candidate_pixels[item] for item in neighbors):
                    boundary_count += 1
                    supported_boundary_count += bool(moderate_supported_pixels[index])
            boundary_supported_fraction = (
                supported_boundary_count / boundary_count if boundary_count else 0.0
            )
            rectangular_enclosed_fill = (
                component_density >= 0.45
                and min(component_width, component_height) >= max(12, support_radius * 3)
                and min(side_support) >= 0.20
            )
            shaped_enclosed_fill = (
                0.25 <= component_density <= 0.90
                and min(component_width, component_height) >= max(12, support_radius * 3)
                and boundary_supported_fraction >= 0.70
                and strong_support_density >= 0.04
            )
            has_support = (
                support_density >= 0.18
                or strong_outline
                or rectangular_enclosed_fill
                or shaped_enclosed_fill
            )
        if not has_support:
            for index in component:
                unsupported_pixels[index] = 255
    return Image.frombytes("L", (width, height), bytes(unsupported_pixels))


def inspect_light_background_risk(path: Path) -> dict:
    """Detect source-white foreground that would disappear on a white page."""
    with Image.open(path) as original:
        original.seek(0)
        rgba = original.convert("RGBA")
    mask = _unsupported_light_foreground_mask(rgba)
    pixels = mask.histogram()[255]
    total = rgba.width * rgba.height
    threshold = max(16, round(total * 0.00002))
    return {
        "unsupported_light_pixels": pixels,
        "unsupported_light_fraction": pixels / total,
        "risk_threshold_pixels": threshold,
        "likely_unreadable_on_white": pixels >= threshold,
    }


def add_light_background_underlay(
    image: Image.Image,
    *,
    underlay_color: tuple[int, int, int] = (32, 36, 38),
) -> tuple[Image.Image, dict]:
    """Add a tight dark underlay only behind unsupported white foreground.

    The source-light pixels remain unchanged. The normal path adds pixels only
    in transparent room behind otherwise unbacked white text or lines. Some
    PowerPoint groups arrive as flattened opaque pixels, so backing behind the
    raster cannot reach the foreground; for those residual components, add a
    compact dark halo in the flattened layer and restore every original
    source-light pixel exactly. Both paths preserve a transparent exterior and
    keep the asset legible on white, dark, and checkerboard review pages.
    """
    rgba = image.convert("RGBA")
    radius = max(2, min(6, round(min(rgba.size) / 500)))
    unsupported = _unsupported_light_foreground_mask(
        rgba,
        support_radius=radius,
    )
    source_pixels = unsupported.histogram()[255]
    total = rgba.width * rgba.height
    threshold = max(16, round(total * 0.00002))
    if source_pixels < threshold:
        return rgba, {
            "applied": False,
            "source_light_pixels": source_pixels,
            "underlay_pixels": 0,
            "underlay_fraction": 0.0,
            "radius": radius,
            "overlay_passes": 0,
            "overlay_pixels": 0,
            "remaining_light_pixels": source_pixels,
            "risk_threshold_pixels": threshold,
            "resolved": True,
        }

    kernel = radius * 2 + 1
    underlay_alpha = unsupported.filter(ImageFilter.MaxFilter(kernel))
    existing_alpha = rgba.getchannel("A")
    transparent_room = ImageChops.invert(existing_alpha)
    added_alpha = ImageChops.multiply(underlay_alpha, transparent_room)
    underlay_pixels = sum(count for value, count in enumerate(added_alpha.histogram()) if value)

    backing = Image.new("RGBA", rgba.size, (*underlay_color, 0))
    backing.putalpha(underlay_alpha)
    result = Image.alpha_composite(backing, rgba)

    source_light = _light_neutral_visible_mask(rgba)
    overlay_radius = max(radius * 2, min(12, round(min(rgba.size) / 180)))
    overlay_kernel = overlay_radius * 2 + 1
    overlay_passes = 0
    overlay_pixels = 0
    remaining = _unsupported_light_foreground_mask(result).histogram()[255]
    for _ in range(3):
        if remaining < threshold:
            break
        residual = _unsupported_light_foreground_mask(result)
        halo = residual.filter(ImageFilter.MaxFilter(overlay_kernel))
        overlay_alpha = ImageChops.multiply(halo, ImageChops.invert(source_light))
        overlay_pixels += sum(
            count for value, count in enumerate(overlay_alpha.histogram()) if value
        )
        overlay = Image.new("RGBA", rgba.size, (*underlay_color, 0))
        overlay.putalpha(overlay_alpha)
        result = Image.alpha_composite(result, overlay)
        # Never let a fallback halo recolor a source-white glyph, line, arrow,
        # or intentional fill. Always restore from the original native export,
        # not from the output of the previous repair pass.
        result = Image.composite(rgba, result, source_light)
        overlay_passes += 1
        remaining = _unsupported_light_foreground_mask(result).histogram()[255]

    return result, {
        "applied": True,
        "source_light_pixels": source_pixels,
        "underlay_pixels": underlay_pixels,
        "underlay_fraction": underlay_pixels / total,
        "radius": radius,
        "color": "#" + "".join(f"{channel:02x}" for channel in underlay_color),
        "overlay_passes": overlay_passes,
        "overlay_pixels": overlay_pixels,
        "remaining_light_pixels": remaining,
        "risk_threshold_pixels": threshold,
        "resolved": remaining < threshold,
    }


def _largest_component(
    mask: bytearray,
    width: int,
    height: int,
    *,
    coverage_mask: bytearray | None = None,
) -> dict:
    """Return geometry for the largest 8-connected component in ``mask``."""
    seen = bytearray(width * height)
    best = {
        "pixels": 0,
        "area_fraction": 0.0,
        "bbox_fraction": 0.0,
        "bbox_density": 0.0,
        "coverage_density": 0.0,
        "width_fraction": 0.0,
        "height_fraction": 0.0,
        "bbox": [0, 0, 0, 0],
    }
    for start, enabled in enumerate(mask):
        if not enabled or seen[start]:
            continue
        seen[start] = 1
        queue = deque([start])
        pixels = 0
        start_y, start_x = divmod(start, width)
        min_x = max_x = start_x
        min_y = max_y = start_y
        while queue:
            position = queue.popleft()
            y, x = divmod(position, width)
            pixels += 1
            min_x = min(min_x, x)
            max_x = max(max_x, x)
            min_y = min(min_y, y)
            max_y = max(max_y, y)
            for neighbor_y in range(max(0, y - 1), min(height, y + 2)):
                row = neighbor_y * width
                for neighbor_x in range(max(0, x - 1), min(width, x + 2)):
                    neighbor = row + neighbor_x
                    if mask[neighbor] and not seen[neighbor]:
                        seen[neighbor] = 1
                        queue.append(neighbor)
        if pixels > best["pixels"]:
            bbox_width = max_x - min_x + 1
            bbox_height = max_y - min_y + 1
            total = width * height
            coverage_pixels = 0
            if coverage_mask is not None:
                for y in range(min_y, max_y + 1):
                    row = y * width
                    coverage_pixels += sum(
                        coverage_mask[row + x] for x in range(min_x, max_x + 1)
                    )
            best = {
                "pixels": pixels,
                "area_fraction": pixels / total,
                "bbox_fraction": bbox_width * bbox_height / total,
                "bbox_density": pixels / (bbox_width * bbox_height),
                "coverage_density": (
                    coverage_pixels / (bbox_width * bbox_height)
                    if coverage_mask is not None
                    else 0.0
                ),
                "width_fraction": bbox_width / width,
                "height_fraction": bbox_height / height,
                "bbox": [min_x, min_y, max_x + 1, max_y + 1],
            }
    return best


def _largest_cutout_backdrop_component(
    mask: bytearray,
    width: int,
    height: int,
    *,
    opaque: bytearray,
) -> dict | None:
    """Return the largest flat component shaped like a cutout-image backdrop."""
    seen = bytearray(width * height)
    total = width * height
    best: dict | None = None
    for start, enabled in enumerate(mask):
        if not enabled or seen[start]:
            continue
        seen[start] = 1
        queue = deque([start])
        pixels = 0
        start_y, start_x = divmod(start, width)
        min_x = max_x = start_x
        min_y = max_y = start_y
        while queue:
            position = queue.popleft()
            y, x = divmod(position, width)
            pixels += 1
            min_x = min(min_x, x)
            max_x = max(max_x, x)
            min_y = min(min_y, y)
            max_y = max(max_y, y)
            for neighbor_y in range(max(0, y - 1), min(height, y + 2)):
                row = neighbor_y * width
                for neighbor_x in range(max(0, x - 1), min(width, x + 2)):
                    neighbor = row + neighbor_x
                    if mask[neighbor] and not seen[neighbor]:
                        seen[neighbor] = 1
                        queue.append(neighbor)

        bbox_width = max_x - min_x + 1
        bbox_height = max_y - min_y + 1
        bbox_area = bbox_width * bbox_height
        coverage_pixels = 0
        for y in range(min_y, max_y + 1):
            row = y * width
            coverage_pixels += sum(opaque[row + x] for x in range(min_x, max_x + 1))
        component = {
            "pixels": pixels,
            "area_fraction": pixels / total,
            "bbox_fraction": bbox_area / total,
            "bbox_density": pixels / bbox_area,
            "coverage_density": coverage_pixels / bbox_area,
            "width_fraction": bbox_width / width,
            "height_fraction": bbox_height / height,
            "bbox": [min_x, min_y, max_x + 1, max_y + 1],
        }
        if not (
            component["area_fraction"] >= 0.005
            and component["bbox_fraction"] >= 0.01
            and component["bbox_fraction"] < 0.65
            and component["width_fraction"] >= 0.06
            and component["height_fraction"] >= 0.08
            and component["coverage_density"] >= 0.92
            and 0.15 <= component["bbox_density"] <= 0.70
        ):
            continue
        if best is None or component["pixels"] > best["pixels"]:
            best = component
    return best


def inspect_canvas_risk(path: Path) -> dict:
    """Detect a slide-sized flat canvas hidden inside a transparent raster.

    The check works on a small thumbnail. It looks for large connected black,
    white, or quantized flat-color regions whose bounding boxes span most of the
    image. This catches the common failure mode where transparent padding is
    added around an otherwise opaque crop of a PowerPoint slide.
    """
    with Image.open(path) as original:
        original.seek(0)
        image = original.convert("RGBA")
        alpha_min, alpha_max = image.getchannel("A").getextrema()
        sample = image.copy()
    resampling = getattr(Image, "Resampling", Image)
    sample.thumbnail((360, 240), resampling.LANCZOS)
    width, height = sample.size
    pixel_data = (
        sample.get_flattened_data()
        if hasattr(sample, "get_flattened_data")
        else sample.getdata()
    )
    pixels = list(pixel_data)
    total = width * height
    opaque = bytearray(alpha >= 245 for _, _, _, alpha in pixels)
    opaque_component = _largest_component(opaque, width, height)

    black_mask = bytearray(
        is_opaque and max(red, green, blue) <= 28
        for is_opaque, (red, green, blue, _) in zip(opaque, pixels)
    )
    white_mask = bytearray(
        is_opaque and min(red, green, blue) >= 242
        for is_opaque, (red, green, blue, _) in zip(opaque, pixels)
    )
    black = _largest_component(
        black_mask,
        width,
        height,
        coverage_mask=opaque,
    )
    white = _largest_component(
        white_mask,
        width,
        height,
        coverage_mask=opaque,
    )

    color_counts: dict[int, int] = {}
    packed_colors: list[int] = []
    for is_opaque, (red, green, blue, _) in zip(opaque, pixels):
        packed = (red // 16) * 256 + (green // 16) * 16 + blue // 16
        packed_colors.append(packed)
        if is_opaque:
            color_counts[packed] = color_counts.get(packed, 0) + 1
    ranked = sorted(color_counts, key=color_counts.get, reverse=True)[:12]
    flat_components = []
    for packed in ranked:
        component = _largest_component(
            bytearray(
                is_opaque and color == packed
                for is_opaque, color in zip(opaque, packed_colors)
            ),
            width,
            height,
            coverage_mask=opaque,
        )
        red = packed // 256
        green = (packed // 16) % 16
        blue = packed % 16
        component["color_bin"] = [red * 16 + 8, green * 16 + 8, blue * 16 + 8]
        flat_components.append(component)
    flat_components.sort(key=lambda item: item["bbox_fraction"], reverse=True)
    flat_components = flat_components[:5]

    footprint_score = (
        opaque_component["bbox_fraction"]
        if opaque_component["area_fraction"] >= 0.25
        and opaque_component["width_fraction"] >= 0.65
        and opaque_component["height_fraction"] >= 0.65
        and opaque_component["bbox_density"] >= 0.90
        else 0.0
    )
    canvas_score = max(
        footprint_score,
        black["bbox_fraction"]
        if black["area_fraction"] >= 0.08 and black["bbox_density"] >= 0.84
        else 0.0,
        white["bbox_fraction"]
        if white["area_fraction"] >= 0.08 and white["bbox_density"] >= 0.84
        else 0.0,
        max(
            (
                component["bbox_fraction"]
                for component in flat_components
                if component["area_fraction"] >= 0.08
                and component["width_fraction"] >= 0.65
                and component["height_fraction"] >= 0.65
                and component["bbox_density"] >= 0.84
            ),
            default=0.0,
        ),
    )
    clear_fraction = sum(alpha == 0 for _, _, _, alpha in pixels) / total
    largest_flat_area = max(
        black["area_fraction"],
        white["area_fraction"],
        max(
            (component["area_fraction"] for component in flat_components),
            default=0.0,
        ),
    )
    # Internal cutout failures observed in PowerPoint are opaque near-black
    # picture backdrops. Inspect every component so a legitimate black equation
    # panel does not hide a smaller cutout failure elsewhere in the same asset.
    internal_flat_backdrop = _largest_cutout_backdrop_component(
        black_mask,
        width,
        height,
        opaque=opaque,
    )
    strong_canvas = (
        canvas_score >= 0.80
        and largest_flat_area >= 0.25
        and clear_fraction <= 0.15
    )
    return {
        "sample_width": width,
        "sample_height": height,
        "alpha_min": alpha_min,
        "alpha_max": alpha_max,
        "clear_fraction": clear_fraction,
        "canvas_score": canvas_score,
        "largest_flat_area_fraction": largest_flat_area,
        "largest_opaque_component": opaque_component,
        "largest_black_component": black,
        "largest_white_component": white,
        "dominant_flat_components": flat_components,
        "internal_flat_backdrop": internal_flat_backdrop,
        "likely_internal_flat_backdrop": bool(
            internal_flat_backdrop and clear_fraction >= 0.15
        ),
        "likely_canvas": canvas_score >= 0.45 or (alpha_min == 255 and alpha_max == 255),
        "strong_canvas": strong_canvas,
    }


def difference_hash(path: Path) -> str | None:
    """Return a 64-bit dHash for comparing raster candidates, or None on failure."""
    try:
        with Image.open(path) as image:
            image.seek(0)
            resampling = getattr(Image, "Resampling", Image)
            gray = image.convert("RGBA").convert("L").resize((9, 8), resampling.LANCZOS)
            pixel_data = gray.get_flattened_data() if hasattr(gray, "get_flattened_data") else gray.getdata()
            pixels = list(pixel_data)
    except Exception:
        return None

    bits = 0
    for row in range(8):
        offset = row * 9
        for column in range(8):
            bits = (bits << 1) | int(pixels[offset + column] > pixels[offset + column + 1])
    return f"{bits:016x}"


def parse_hex_color(value: str) -> tuple[int, int, int]:
    raw = value.strip().lstrip("#")
    if len(raw) == 3:
        raw = "".join(character * 2 for character in raw)
    if len(raw) != 6:
        raise ValueError("Background color must be #RGB or #RRGGBB")
    try:
        return tuple(int(raw[index:index + 2], 16) for index in (0, 2, 4))
    except ValueError as exc:
        raise ValueError("Background color must be hexadecimal") from exc


def _color_distance(left: tuple[int, ...], right: tuple[int, ...]) -> int:
    return max(abs(left[index] - right[index]) for index in range(3))


def _infer_corner_background(image: Image.Image, tolerance: int) -> tuple[int, int, int]:
    width, height = image.size
    pixels = image.load()
    corner_pixels = [
        pixels[0, 0],
        pixels[width - 1, 0],
        pixels[0, height - 1],
        pixels[width - 1, height - 1],
    ]
    corners = [pixel[:3] for pixel in corner_pixels if pixel[3] == 255]
    if len(corners) < 3:
        raise ValueError(
            "Cannot infer a flat background from fewer than three opaque corners; "
            "the image may already be transparent, so pass --background explicitly "
            "or omit --transparent"
        )
    best_cluster = []
    for candidate in corners:
        cluster = [color for color in corners if _color_distance(candidate, color) <= tolerance]
        if len(cluster) > len(best_cluster):
            best_cluster = cluster
    if len(best_cluster) < 3:
        raise ValueError(
            "Cannot infer a uniform edge background from at least three corners; "
            "pass --background explicitly or keep the render opaque"
        )
    channels = zip(*best_cluster)
    return tuple(round(sum(values) / len(best_cluster)) for values in channels)


def remove_edge_background(
    image: Image.Image,
    *,
    tolerance: int = 12,
    background: tuple[int, int, int] | None = None,
) -> tuple[Image.Image, dict]:
    """Make only edge-connected pixels near a flat background color transparent.

    Enclosed pixels of the same color remain opaque, so white equation fills and
    labels surrounded by artwork are not globally keyed out.
    """
    if not 0 <= tolerance <= 255:
        raise ValueError("Tolerance must be between 0 and 255")

    rgba = image.convert("RGBA")
    width, height = rgba.size
    if width == 0 or height == 0:
        raise ValueError("Image is empty")
    background = background or _infer_corner_background(rgba, tolerance)
    pixels = rgba.load()
    visited = bytearray(width * height)
    queue: deque[tuple[int, int]] = deque()

    def index(x: int, y: int) -> int:
        return y * width + x

    def matches(x: int, y: int) -> bool:
        pixel = pixels[x, y]
        return pixel[3] == 0 or _color_distance(pixel, background) <= tolerance

    def enqueue(x: int, y: int) -> None:
        position = index(x, y)
        if not visited[position] and matches(x, y):
            visited[position] = 1
            queue.append((x, y))

    for x in range(width):
        enqueue(x, 0)
        enqueue(x, height - 1)
    for y in range(height):
        enqueue(0, y)
        enqueue(width - 1, y)

    removed = 0
    while queue:
        x, y = queue.popleft()
        red, green, blue, alpha = pixels[x, y]
        if alpha:
            pixels[x, y] = (red, green, blue, 0)
            removed += 1
        if x:
            enqueue(x - 1, y)
        if x + 1 < width:
            enqueue(x + 1, y)
        if y:
            enqueue(x, y - 1)
        if y + 1 < height:
            enqueue(x, y + 1)

    stats = {
        "background": "#" + "".join(f"{channel:02x}" for channel in background),
        "tolerance": tolerance,
        "removed_pixels": removed,
        "removed_fraction": removed / (width * height),
    }
    return rgba, stats


def remove_large_flat_backdrop(
    image: Image.Image,
    *,
    background: tuple[int, int, int],
    tolerance: int = 12,
    minimum_area_fraction: float = 0.005,
) -> tuple[Image.Image, dict]:
    """Remove large connected flat-color backdrops embedded inside a visual.

    This is intentionally opt-in. A qualifying component must be large, must
    sit inside an almost fully opaque rectangular picture footprint, and must
    leave non-background foreground inside that footprint. Small same-color
    details such as text, pupils, rules, and arrowheads remain untouched.
    """
    if not 0 <= tolerance <= 255:
        raise ValueError("Tolerance must be between 0 and 255")
    if not 0 < minimum_area_fraction < 1:
        raise ValueError("Minimum area fraction must be between 0 and 1")

    rgba = image.convert("RGBA")
    width, height = rgba.size
    pixels = rgba.load()
    total = width * height
    candidates = bytearray(total)
    for y in range(height):
        row = y * width
        for x in range(width):
            red, green, blue, alpha = pixels[x, y]
            if alpha >= 245 and _color_distance((red, green, blue), background) <= tolerance:
                candidates[row + x] = 1

    seen = bytearray(total)
    removed_components = 0
    removed_pixels = 0
    qualifying_boxes: list[list[int]] = []
    minimum_pixels = max(64, round(total * minimum_area_fraction))
    for start, enabled in enumerate(candidates):
        if not enabled or seen[start]:
            continue
        seen[start] = 1
        queue = deque([start])
        component: list[int] = []
        start_y, start_x = divmod(start, width)
        min_x = max_x = start_x
        min_y = max_y = start_y
        while queue:
            position = queue.popleft()
            component.append(position)
            y, x = divmod(position, width)
            min_x = min(min_x, x)
            max_x = max(max_x, x)
            min_y = min(min_y, y)
            max_y = max(max_y, y)
            if x:
                neighbor = position - 1
                if candidates[neighbor] and not seen[neighbor]:
                    seen[neighbor] = 1
                    queue.append(neighbor)
            if x + 1 < width:
                neighbor = position + 1
                if candidates[neighbor] and not seen[neighbor]:
                    seen[neighbor] = 1
                    queue.append(neighbor)
            if y:
                neighbor = position - width
                if candidates[neighbor] and not seen[neighbor]:
                    seen[neighbor] = 1
                    queue.append(neighbor)
            if y + 1 < height:
                neighbor = position + width
                if candidates[neighbor] and not seen[neighbor]:
                    seen[neighbor] = 1
                    queue.append(neighbor)

        if len(component) < minimum_pixels:
            continue
        box_width = max_x - min_x + 1
        box_height = max_y - min_y + 1
        if min(box_width, box_height) < 8:
            continue
        box_area = box_width * box_height
        opaque_pixels = 0
        for y in range(min_y, max_y + 1):
            for x in range(min_x, max_x + 1):
                opaque_pixels += pixels[x, y][3] >= 245
        opaque_density = opaque_pixels / box_area
        background_density = len(component) / box_area
        if opaque_density < 0.92 or not 0.15 <= background_density <= 0.70:
            continue

        for position in component:
            y, x = divmod(position, width)
            red, green, blue, _ = pixels[x, y]
            pixels[x, y] = (red, green, blue, 0)
        removed_components += 1
        removed_pixels += len(component)
        qualifying_boxes.append([min_x, min_y, max_x + 1, max_y + 1])

    return rgba, {
        "background": "#" + "".join(f"{channel:02x}" for channel in background),
        "tolerance": tolerance,
        "minimum_area_fraction": minimum_area_fraction,
        "removed_components": removed_components,
        "removed_pixels": removed_pixels,
        "removed_fraction": removed_pixels / total,
        "boxes": qualifying_boxes,
    }


def trim_transparent(image: Image.Image, padding: int = 0) -> Image.Image:
    """Crop to non-transparent content and add transparent pixel padding."""
    if padding < 0:
        raise ValueError("Padding cannot be negative")
    rgba = image.convert("RGBA")
    bounds = rgba.getchannel("A").getbbox()
    if bounds is None:
        raise ValueError("Image contains no visible pixels after background removal")
    cropped = rgba.crop(bounds)
    if not padding:
        return cropped
    canvas = Image.new("RGBA", (cropped.width + 2 * padding, cropped.height + 2 * padding), (0, 0, 0, 0))
    # Paste without a mask so semi-transparent antialiased edge pixels retain
    # their original alpha instead of having it multiplied a second time.
    canvas.paste(cropped, (padding, padding))
    return canvas
