"""
Color extraction and manipulation utilities for PPTX Rethemer.
"""

import io
from collections import Counter

try:
    from PIL import Image
except ImportError:
    Image = None


def hex_to_rgb(h):
    """Convert hex color string to RGB tuple."""
    h = h.lstrip("#").upper()
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb_to_hex(r, g, b):
    """Convert RGB tuple to hex string (no # prefix)."""
    return "{:02X}{:02X}{:02X}".format(r, g, b)


def rgb_luminance(r, g, b):
    """Calculate perceptual luminance (0.0 to 1.0)."""
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0


def is_neutral(r, g, b, threshold=15):
    """Check if a color is neutral/grey (small spread between channels)."""
    return (max(r, g, b) - min(r, g, b)) <= threshold


def color_distance(c1, c2):
    """Calculate Euclidean distance between two RGB colors."""
    return sum((a - b) ** 2 for a, b in zip(c1, c2)) ** 0.5


def cluster_similar_colors(colors, threshold=30):
    """
    Cluster similar colors together.
    Returns list of (representative_color, count) tuples.
    """
    if not colors:
        return []

    # Count occurrences
    color_counts = Counter(colors)
    unique_colors = list(color_counts.keys())

    # Merge similar colors
    clusters = []
    used = set()

    for color in sorted(unique_colors, key=lambda c: -color_counts[c]):
        if color in used:
            continue

        cluster_count = color_counts[color]
        used.add(color)

        # Find similar colors and merge
        for other in unique_colors:
            if other not in used and color_distance(color, other) < threshold:
                cluster_count += color_counts[other]
                used.add(other)

        clusters.append((color, cluster_count))

    return sorted(clusters, key=lambda x: -x[1])


def extract_colors_from_image(image_path_or_bytes, num_colors=10, sample_step=10):
    """
    Extract dominant colors from an image.

    Args:
        image_path_or_bytes: Path to image file or bytes
        num_colors: Maximum number of colors to return
        sample_step: Sample every Nth pixel (higher = faster but less accurate)

    Returns:
        List of hex color strings (no # prefix), sorted by frequency
    """
    if Image is None:
        raise ImportError("Pillow is required for color extraction. Install with: pip install Pillow")

    # Load image
    if isinstance(image_path_or_bytes, bytes):
        img = Image.open(io.BytesIO(image_path_or_bytes))
    else:
        img = Image.open(image_path_or_bytes)

    # Convert to RGB
    img = img.convert("RGB")

    # Sample pixels
    width, height = img.size
    pixels = []

    for y in range(0, height, sample_step):
        for x in range(0, width, sample_step):
            pixel = img.getpixel((x, y))
            # Skip near-white and near-black pixels
            if not is_neutral(pixel[0], pixel[1], pixel[2]):
                if not (pixel[0] > 240 and pixel[1] > 240 and pixel[2] > 240):  # Skip white
                    if not (pixel[0] < 15 and pixel[1] < 15 and pixel[2] < 15):  # Skip black
                        pixels.append(pixel)

    if not pixels:
        return []

    # Cluster and get dominant colors
    clusters = cluster_similar_colors(pixels, threshold=30)

    # Convert to hex
    result = []
    for (r, g, b), count in clusters[:num_colors]:
        hex_color = rgb_to_hex(r, g, b)
        result.append(hex_color)

    return result


def build_color_map(source_colors, brand_colors):
    """
    Build a mapping from source colors to brand colors based on luminance.

    Args:
        source_colors: Dict of {hex_color: count} from source PPTX
        brand_colors: List of brand hex colors

    Returns:
        Dict of {old_hex: new_hex} mappings
    """
    # Calculate luminance for brand colors
    brand_lum = {}
    for h in brand_colors:
        r, g, b = hex_to_rgb(h)
        brand_lum[h.upper()] = rgb_luminance(r, g, b)

    # Map each source color to closest brand color by luminance
    color_map = {}
    for hex_color in source_colors:
        r, g, b = hex_to_rgb(hex_color)
        if is_neutral(r, g, b):
            continue  # Skip neutrals

        lum = rgb_luminance(r, g, b)
        # Find brand color with closest luminance
        best_brand = min(brand_lum.items(), key=lambda x: abs(x[1] - lum))
        color_map[hex_color.upper()] = best_brand[0]

    return color_map


def format_color_preview(hex_color):
    """Format a color for terminal display with description."""
    r, g, b = hex_to_rgb(hex_color)
    lum = rgb_luminance(r, g, b)

    if lum < 0.3:
        desc = "dark"
    elif lum > 0.7:
        desc = "bright"
    else:
        desc = "mid"

    return f"#{hex_color} ({desc}, L={lum:.2f})"
