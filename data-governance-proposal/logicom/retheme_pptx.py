"""
=============================================================================
PPTX RETHEMER - Single-script solution to rebrand a PowerPoint presentation.
=============================================================================

Usage:
  1. Edit the CONFIGURATION section below.
  2. Run:  python retheme_pptx.py
  3. The output file will be created at OUTPUT_PPTX.

Requirements:
  pip install python-pptx lxml Pillow
=============================================================================
"""

import zipfile
import re
import os
import sys
import shutil
import tempfile
from collections import Counter
from lxml import etree
from pptx import Presentation
from pptx.util import Emu
from PIL import Image
import io

# =============================================================================
# CONFIGURATION - Edit this section for each project
# =============================================================================

# Source and output PPTX paths
SOURCE_PPTX = r"Logicom Public - EDW Design v1.1 (without financials).pptx"
OUTPUT_PPTX = r"Aegean.pptx"

# Client names: old names to find (case-insensitive), new name to replace with
NEW_CLIENT_NAME = "Aegean"
OLD_CLIENT_NAMES = [
    "Logicom",
    "Logicom Public",
    "Accenture",
]

# Additional text to replace (e.g. company names in copyright footers).
# Each entry is (old_text, new_text). Case-insensitive matching is applied.
EXTRA_TEXT_REPLACEMENTS = [
]

# Brand colors - list of hex codes (without #). Minimum 2.
# The script maps source colors by luminance: darkest brand color replaces
# dark source colors, brightest replaces bright source colors, etc.
BRAND_COLORS = ["00678d", "3385a4", "66a4bb", "99c2d1"]

# New logo file (PNG, JPG, or WEBP). Set to None or "" to skip logo replacement.
NEW_LOGO_FILE = r"aegean_logo.png"

# Theme name (appears in PowerPoint theme picker)
THEME_NAME = "Aegean"

# =============================================================================
# END OF CONFIGURATION - No edits needed below this line
# =============================================================================

# XML namespaces
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ---- Color helpers ----

def hex_to_rgb(h):
    h = h.lstrip("#").upper()
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb_luminance(r, g, b):
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0


def is_neutral(r, g, b):
    """A color is neutral/grey if the spread between channels is small."""
    return (max(r, g, b) - min(r, g, b)) <= 15


# ---- Build color mapping ----

def build_color_map(source_pptx_path, brand_colors):
    """
    Scan the source PPTX for every unique srgbClr hex and SVG color.
    Map each non-neutral color to the brand color with closest luminance.
    Returns {OLD_HEX: NEW_HEX} (all uppercase, no #).
    """
    brand_lum = {}
    for h in brand_colors:
        r, g, b = hex_to_rgb(h)
        brand_lum[h.upper()] = rgb_luminance(r, g, b)

    source_colors = Counter()

    with zipfile.ZipFile(source_pptx_path, "r") as z:
        for fname in z.namelist():
            if fname.endswith((".xml", ".rels")):
                content = z.read(fname).decode("utf-8", errors="ignore")
                for m in re.findall(r'<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', content):
                    source_colors[m.upper()] += 1
            elif fname.endswith(".svg"):
                content = z.read(fname).decode("utf-8", errors="ignore")
                for m in re.findall(r'(?:fill|stroke)=["\']#([0-9A-Fa-f]{6})["\']', content):
                    source_colors[m.upper()] += 1
                for r_, g_, b_ in re.findall(r'rgb\((\d+),\s*(\d+),\s*(\d+)\)', content):
                    hx = "{:02X}{:02X}{:02X}".format(int(r_), int(g_), int(b_))
                    source_colors[hx] += 1

    color_map = {}
    for hex_color in source_colors:
        r, g, b = hex_to_rgb(hex_color)
        if is_neutral(r, g, b):
            continue
        lum = rgb_luminance(r, g, b)
        best_brand = min(brand_lum.items(), key=lambda x: abs(x[1] - lum))
        color_map[hex_color] = best_brand[0]

    return color_map, source_colors


def print_color_map(color_map, source_colors, brand_colors):
    brand_lum = {}
    for h in brand_colors:
        r, g, b = hex_to_rgb(h)
        brand_lum[h.upper()] = rgb_luminance(r, g, b)

    print("")
    print("  Brand colors (dark to bright):")
    for h in sorted(brand_lum, key=lambda x: brand_lum[x]):
        print("    #{} luminance={:.4f}".format(h, brand_lum[h]))

    print("")
    print("  {:12s} {:>8s}  ->  {:12s} {:>8s} {:>6s}".format(
        "Old Color", "Old Lum", "New Color", "New Lum", "Count"))
    print("  " + "-" * 58)
    for h in sorted(color_map, key=lambda x: -source_colors.get(x, 0)):
        r, g, b = hex_to_rgb(h)
        old_lum = rgb_luminance(r, g, b)
        new_h = color_map[h]
        new_lum = brand_lum[new_h]
        cnt = source_colors.get(h, 0)
        print("  #{:<10s} {:>7.4f}  ->  #{:<10s} {:>7.4f} {:>6d}".format(
            h, old_lum, new_h, new_lum, cnt))

    mapped_counts = Counter(color_map.values())
    print("")
    for brand_h in brand_colors:
        print("  Mapped to #{}: {} source colors".format(brand_h.upper(), mapped_counts.get(brand_h.upper(), 0)))
    print("  Neutrals skipped (black/white/greys)")


# ---- Logo helpers ----

def load_logo_png(logo_path):
    """Load any image format and return PNG bytes."""
    if not logo_path or not os.path.exists(logo_path):
        return None
    img = Image.open(logo_path).convert("RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue(), img.width, img.height


def find_logo_images(pptx_path):
    """
    Scan the source PPTX for images likely to be logos:
    - All images referenced in slide masters and layouts (via relationship files)
    - Images on individual slides that are EMF with logo-like names
    - Images on individual slides that visually match known logo patterns

    Returns a dict {media_filename: description} of images to replace.
    """
    logos = {}

    with zipfile.ZipFile(pptx_path, "r") as z:
        # Step 1: Find all images referenced from masters and layouts
        master_layout_images = set()
        for item in z.namelist():
            if ("slideMaster" in item or "slideLayout" in item) and item.endswith(".rels"):
                content = z.read(item).decode("utf-8", errors="ignore")
                for m in re.finditer(r'Target="[^"]*/(image\d+\.\w+)"', content):
                    master_layout_images.add(m.group(1))

        # Step 2: Check each master/layout image
        for img_name in master_layout_images:
            img_path = "ppt/media/" + img_name
            if img_path not in z.namelist():
                continue
            data = z.read(img_path)
            size = len(data)

            # EMF files in masters/layouts are almost certainly logos
            if img_name.endswith(".emf"):
                # Check EMF header for logo-related names
                text_content = data.decode("utf-16-le", errors="ignore")
                if any(kw in text_content.lower() for kw in ["logo", "acc_", "accenture"]):
                    logos[img_path] = "Logo EMF (master/layout, name match)"
                elif size < 50000:
                    logos[img_path] = "Small EMF in master/layout"

            # Small PNGs in masters/layouts are likely icons/logos
            elif img_name.endswith(".png") and size < 250000:
                # Skip very large images (backgrounds)
                logos[img_path] = "PNG in master/layout ({} bytes)".format(size)

        # Step 3: Scan slides for images that are likely logos
        # (small images in header/footer areas, EMFs with logo names)
        all_names = z.namelist()
        for item in all_names:
            if item.startswith("ppt/slides/_rels/") and item.endswith(".rels"):
                content = z.read(item).decode("utf-8", errors="ignore")
                for m in re.finditer(r'Target="[^"]*/(image\d+\.emf)"', content):
                    img_path = "ppt/media/" + m.group(1)
                    if img_path in z.namelist() and img_path not in logos:
                        data = z.read(img_path)
                        text_content = data.decode("utf-16-le", errors="ignore")
                        if any(kw in text_content.lower() for kw in ["logo", "acc_", "accenture"]):
                            logos[img_path] = "Logo EMF on slide (name match)"

    return logos


def find_client_logo_images(pptx_path, old_client_names):
    """
    Find images that are likely the OLD CLIENT's logo by checking:
    - All slide picture shapes and matching by proximity to client name text
    - Small images on title/first slides
    Returns {media_path: description}
    """
    logos = {}
    tmp = os.path.join(tempfile.gettempdir(), "_client_logo_scan.pptx")
    shutil.copy2(pptx_path, tmp)

    try:
        prs = Presentation(tmp)

        for idx, slide in enumerate(prs.slides):
            # Check if this slide mentions any old client name
            slide_has_client_name = False
            for shape in slide.shapes:
                try:
                    if shape.has_text_frame:
                        txt = shape.text_frame.text.lower()
                        for old_name in old_client_names:
                            if old_name.lower() in txt:
                                slide_has_client_name = True
                                break
                except Exception:
                    pass

            # On the first slide only, check picture shapes for logos
            # (client name slides are too broad - they'd catch content images)
            if idx == 0:
                for shape in slide.shapes:
                    try:
                        if shape.shape_type == 13:  # Picture
                            blips = shape._element.findall(".//{%s}blip" % A_NS)
                            for b in blips:
                                embed = b.get("{%s}embed" % R_NS)
                                if embed:
                                    try:
                                        rel = slide.part.rels[embed]
                                        pname = str(rel.target_part.partname)
                                        # Normalize: strip leading / to match ZIP paths
                                        pname_norm = pname.lstrip("/")
                                        bsize = len(rel.target_part.blob)
                                        # Small-to-medium images are likely logos
                                        if bsize < 250000 and pname_norm not in logos:
                                            logos[pname_norm] = "Slide 0 image ({} bytes)".format(bsize)
                                    except Exception:
                                        pass
                    except Exception:
                        pass

            # On all slides, check for EMF images with logo-like names
            for shape in slide.shapes:
                try:
                    if shape.shape_type == 13:
                        blips = shape._element.findall(".//{%s}blip" % A_NS)
                        for b in blips:
                            embed = b.get("{%s}embed" % R_NS)
                            if embed:
                                try:
                                    rel = slide.part.rels[embed]
                                    pname = str(rel.target_part.partname)
                                    pname_norm = pname.lstrip("/")
                                    if pname.endswith(".emf") and pname_norm not in logos:
                                        emf_data = rel.target_part.blob
                                        emf_text = emf_data.decode("utf-16-le", errors="ignore")
                                        if any(kw in emf_text.lower() for kw in ["logo", "acc_", "accenture"]):
                                            logos[pname_norm] = "Logo EMF on slide {} (name match)".format(idx)
                                except Exception:
                                    pass
                except Exception:
                    pass
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass

    return logos


# ---- Main retheming logic ----

def pass1_pptx_api(src_path, out_path, color_map, logo_png, old_names, new_name, extra_replacements, brand_colors, theme_name):
    """
    Pass 1: Use python-pptx + lxml to:
    - Recolor all srgbClr elements in masters, layouts, slides, notes
    - Remove old logo group from master and add new logo picture
    - Replace text (client names + extra replacements)
    """
    prs = Presentation(src_path)
    stats = {"recolor": 0, "text": 0, "logo_group_removed": False, "logo_added": False}

    # ---- Recolor srgbClr elements everywhere ----
    def recolor_tree(element):
        for elem in element.iter():
            tag_local = etree.QName(elem.tag).localname if isinstance(elem.tag, str) else ""
            if tag_local == "srgbClr":
                val = elem.get("val", "").upper()
                if val in color_map:
                    elem.set("val", color_map[val])
                    stats["recolor"] += 1

    for master in prs.slide_masters:
        try:
            recolor_tree(master.element)
        except Exception:
            pass
        for layout in master.slide_layouts:
            try:
                recolor_tree(layout.element)
            except Exception:
                pass

    for slide in prs.slides:
        try:
            recolor_tree(slide.element)
        except Exception:
            pass
        try:
            if slide.has_notes_slide:
                recolor_tree(slide.notes_slide.element)
        except Exception:
            pass

    # ---- Remove old logo group from master and add new logo ----
    if logo_png:
        logo_data, logo_w, logo_h = logo_png

        for master in prs.slide_masters:
            sp_tree = master.element.find(".//{%s}spTree" % P_NS)
            if sp_tree is None:
                continue

            # Find groups that contain EMF images with logo-like names
            # or any group in the footer area (bottom 10% of slide)
            groups_to_remove = []
            for shape in list(master.shapes):
                try:
                    if shape.shape_type == 6:  # Group shape
                        elem_bytes = etree.tostring(shape._element, encoding="unicode")
                        # Check if group contains logo-related content
                        has_logo_emf = False
                        blips = shape._element.findall(".//{%s}blip" % A_NS)
                        for blip in blips:
                            embed = blip.get("{%s}embed" % R_NS)
                            if embed:
                                try:
                                    rel = master.part.rels[embed]
                                    pname = str(rel.target_part.partname)
                                    if pname.endswith(".emf"):
                                        emf_data = rel.target_part.blob
                                        emf_text = emf_data.decode("utf-16-le", errors="ignore")
                                        if any(kw in emf_text.lower() for kw in ["logo", "acc_", "accenture"]):
                                            has_logo_emf = True
                                except Exception:
                                    pass

                        if has_logo_emf:
                            groups_to_remove.append(shape)
                except Exception:
                    pass

            for shape in groups_to_remove:
                group_left = shape.left
                group_top = shape.top
                group_w = shape.width
                group_h = shape.height
                parent = shape._element.getparent()
                if parent is not None:
                    parent.remove(shape._element)
                    stats["logo_group_removed"] = True
                    print("  Removed logo group '{}' from master".format(shape.name))

                    # Add new logo picture in same position
                    try:
                        logo_tmp = os.path.join(tempfile.gettempdir(), "_new_logo.png")
                        with open(logo_tmp, "wb") as f:
                            f.write(logo_data)

                        image_part, rId = master.part.get_or_add_image_part(logo_tmp)

                        # Scale logo to fit the group's bounding box
                        aspect = logo_w / logo_h
                        fit_h = group_h
                        fit_w = int(fit_h * aspect)
                        if fit_w > group_w:
                            fit_w = group_w
                            fit_h = int(fit_w / aspect)

                        max_id = 0
                        for elem in sp_tree.iter():
                            id_val = elem.get("id")
                            if id_val and id_val.isdigit():
                                max_id = max(max_id, int(id_val))

                        pic_xml = (
                            '<p:pic xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}">'
                            "  <p:nvPicPr>"
                            '    <p:cNvPr id="{id}" name="{name}"/>'
                            "    <p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr>"
                            "    <p:nvPr/>"
                            "  </p:nvPicPr>"
                            "  <p:blipFill>"
                            '    <a:blip r:embed="{rId}"/>'
                            "    <a:stretch><a:fillRect/></a:stretch>"
                            "  </p:blipFill>"
                            "  <p:spPr>"
                            "    <a:xfrm>"
                            '      <a:off x="{left}" y="{top}"/>'
                            '      <a:ext cx="{cx}" cy="{cy}"/>'
                            "    </a:xfrm>"
                            '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                            "  </p:spPr>"
                            "</p:pic>"
                        ).format(
                            p=P_NS, a=A_NS, r=R_NS,
                            id=max_id + 1, name=theme_name + " Logo", rId=rId,
                            left=group_left, top=group_top, cx=fit_w, cy=fit_h,
                        )
                        sp_tree.append(etree.fromstring(pic_xml))
                        stats["logo_added"] = True
                        print("  Added new logo picture to master")

                        try:
                            os.remove(logo_tmp)
                        except Exception:
                            pass
                    except Exception as e:
                        print("  WARNING: Could not add new logo to master: {}".format(e))

    # ---- Text replacement ----
    all_replacements = [(old, new_name) for old in old_names] + list(extra_replacements)

    def replace_text_in_shape(shape):
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    original = run.text
                    new_text = original
                    for old_txt, new_txt in all_replacements:
                        new_text = re.sub(re.escape(old_txt), new_txt, new_text, flags=re.IGNORECASE)
                    if new_text != original:
                        run.text = new_text
                        stats["text"] += 1

    def replace_text_in_table(shape):
        if not shape.has_table:
            return
        for row in shape.table.rows:
            for cell in row.cells:
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        original = run.text
                        new_text = original
                        for old_txt, new_txt in all_replacements:
                            new_text = re.sub(re.escape(old_txt), new_txt, new_text, flags=re.IGNORECASE)
                        if new_text != original:
                            run.text = new_text
                            stats["text"] += 1

    def process_shapes(shapes):
        for shape in shapes:
            try:
                if shape.shape_type == 6:
                    process_shapes(shape.shapes)
                elif shape.has_table:
                    replace_text_in_table(shape)
                elif shape.has_text_frame:
                    replace_text_in_shape(shape)
            except Exception:
                pass

    for slide in prs.slides:
        process_shapes(slide.shapes)
        try:
            if slide.has_notes_slide:
                process_shapes(slide.notes_slide.shapes)
        except Exception:
            pass

    for master in prs.slide_masters:
        process_shapes(master.shapes)
        for layout in master.slide_layouts:
            process_shapes(layout.shapes)

    prs.save(out_path)
    return stats


def pass2_zip_postprocess(pptx_path, out_path, color_map, logo_images, logo_png_data,
                          old_names, new_name, extra_replacements, brand_colors, theme_name):
    """
    Pass 2: Reopen as ZIP and do text-level replacements:
    - Replace srgbClr hex values in all XML/RELS
    - Replace colors in SVG files (hex and rgb() formats)
    - Replace colors in EMF files (best-effort text replacement)
    - Replace logo image blobs
    - Replace theme color scheme block
    - Replace remaining text in raw XML
    """
    stats = {"xml": 0, "svg": 0, "emf": 0, "text_xml": 0, "logos": 0, "theme": 0}

    # Build replacement lists
    xml_color_repls = []
    svg_hex_repls = []
    svg_rgb_repls = []

    for old_hex, new_hex in color_map.items():
        for case_old in [old_hex.upper(), old_hex.lower()]:
            xml_color_repls.append(('val="{}"'.format(case_old), 'val="{}"'.format(new_hex.upper())))
        for case_old in [old_hex.upper(), old_hex.lower()]:
            svg_hex_repls.append(("#{}".format(case_old), "#{}".format(new_hex.upper())))
        r_old, g_old, b_old = hex_to_rgb(old_hex)
        r_new, g_new, b_new = hex_to_rgb(new_hex)
        svg_rgb_repls.append(("rgb({},{},{})".format(r_old, g_old, b_old),
                              "rgb({},{},{})".format(r_new, g_new, b_new)))
        svg_rgb_repls.append(("rgb({}, {}, {})".format(r_old, g_old, b_old),
                              "rgb({}, {}, {})".format(r_new, g_new, b_new)))

    xml_text_repls = []
    all_text = [(old, new_name) for old in old_names] + list(extra_replacements)
    for old_txt, new_txt in all_text:
        xml_text_repls.append((old_txt, new_txt))
        if old_txt.upper() != old_txt:
            xml_text_repls.append((old_txt.upper(), new_txt))
        if old_txt.lower() != old_txt:
            xml_text_repls.append((old_txt.lower(), new_txt))

    # Build theme color scheme XML
    brand_lum = {}
    for h in brand_colors:
        r, g, b = hex_to_rgb(h)
        brand_lum[h.upper()] = rgb_luminance(r, g, b)
    sorted_brand = sorted(brand_lum.items(), key=lambda x: x[1])
    dark = sorted_brand[0][0]
    bright = sorted_brand[-1][0]

    # Distribute colors across theme slots
    theme_slots = {
        "dk2": dark,
        "accent1": dark,
        "accent2": bright,
        "hlink": dark,
        "folHlink": dark,
    }
    # Distribute additional brand colors across accent3-6
    extras = [h for h, _ in sorted_brand[1:-1]] if len(sorted_brand) > 2 else []
    for i, slot in enumerate(["accent3", "accent4", "accent5", "accent6"]):
        if extras:
            theme_slots[slot] = extras[i % len(extras)]
        else:
            theme_slots[slot] = [dark, bright][i % 2]

    theme_clr_xml = '<a:clrScheme xmlns:a="{}" name="{}">'.format(A_NS, theme_name)
    theme_clr_xml += '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    theme_clr_xml += '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    for slot_name in ["dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
                       "accent5", "accent6", "hlink", "folHlink"]:
        if slot_name == "lt2":
            theme_clr_xml += '<a:lt2><a:srgbClr val="E6E6DC"/></a:lt2>'
        else:
            theme_clr_xml += '<a:{0}><a:srgbClr val="{1}"/></a:{0}>'.format(
                slot_name, theme_slots[slot_name])
    theme_clr_xml += "</a:clrScheme>"

    with zipfile.ZipFile(pptx_path, "r") as zin:
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.namelist():
                data = zin.read(item)

                # ---- Replace logo image blobs ----
                if item in logo_images and logo_png_data:
                    old_size = len(data)
                    data = logo_png_data
                    stats["logos"] += 1
                    print("  Replaced logo: {} ({} -> {} bytes)".format(item, old_size, len(data)))

                # ---- Theme XML: replace color scheme ----
                elif "theme/theme" in item and item.endswith(".xml"):
                    content = data.decode("utf-8", errors="ignore")
                    new_content = re.sub(
                        r"<a:clrScheme[^>]*>.*?</a:clrScheme>",
                        theme_clr_xml,
                        content,
                        flags=re.DOTALL,
                    )
                    if new_content != content:
                        stats["theme"] += 1
                    # Also do color replacements in theme
                    for old_val, new_val in xml_color_repls:
                        new_content = new_content.replace(old_val, new_val)
                    data = new_content.encode("utf-8")

                # ---- XML/RELS: color + text replacements ----
                elif item.endswith((".xml", ".rels")):
                    content = data.decode("utf-8", errors="ignore")
                    modified = False
                    for old_val, new_val in xml_color_repls:
                        if old_val in content:
                            content = content.replace(old_val, new_val)
                            modified = True
                    for old_txt, new_txt in xml_text_repls:
                        if old_txt in content:
                            content = content.replace(old_txt, new_txt)
                            stats["text_xml"] += 1
                            modified = True
                    if modified:
                        stats["xml"] += 1
                    data = content.encode("utf-8")

                # ---- SVG: hex and rgb() color replacements ----
                elif item.endswith(".svg"):
                    content = data.decode("utf-8", errors="ignore")
                    modified = False
                    for old_val, new_val in svg_hex_repls:
                        if old_val in content:
                            content = content.replace(old_val, new_val)
                            modified = True
                    for old_val, new_val in svg_rgb_repls:
                        if old_val in content:
                            content = content.replace(old_val, new_val)
                            modified = True
                    if modified:
                        stats["svg"] += 1
                    data = content.encode("utf-8")

                # ---- EMF: best-effort text-based color replacement ----
                elif item.endswith(".emf") and item not in logo_images:
                    try:
                        content = data.decode("latin-1", errors="ignore")
                        modified = False
                        for old_hex, new_hex in color_map.items():
                            for case_old in [old_hex.upper(), old_hex.lower()]:
                                if case_old in content:
                                    content = content.replace(case_old, new_hex.upper())
                                    modified = True
                        if modified:
                            stats["emf"] += 1
                            data = content.encode("latin-1")
                    except Exception:
                        pass

                zout.writestr(item, data)

    return stats


# ---- Main ----

def main():
    # Resolve paths relative to script directory
    script_dir = os.path.dirname(os.path.abspath(__file__))

    src = SOURCE_PPTX if os.path.isabs(SOURCE_PPTX) else os.path.join(script_dir, SOURCE_PPTX)
    out = OUTPUT_PPTX if os.path.isabs(OUTPUT_PPTX) else os.path.join(script_dir, OUTPUT_PPTX)
    logo_file = None
    if NEW_LOGO_FILE:
        logo_file = NEW_LOGO_FILE if os.path.isabs(NEW_LOGO_FILE) else os.path.join(script_dir, NEW_LOGO_FILE)

    if not os.path.exists(src):
        print("ERROR: Source file not found: {}".format(src))
        sys.exit(1)

    # Work in temp to avoid OneDrive / cloud sync locking issues
    tmp_dir = tempfile.mkdtemp(prefix="retheme_")
    tmp_src = os.path.join(tmp_dir, "source.pptx")
    tmp_p1 = os.path.join(tmp_dir, "pass1.pptx")
    tmp_p2 = os.path.join(tmp_dir, "pass2.pptx")
    shutil.copy2(src, tmp_src)

    print("=" * 60)
    print("PPTX RETHEMER")
    print("=" * 60)
    print("Source: {}".format(src))
    print("Output: {}".format(out))
    print("New client: {}".format(NEW_CLIENT_NAME))
    print("")

    # ---- Step 1: Analyze colors and build mapping ----
    print("--- Step 1: Analyzing colors ---")
    color_map, source_colors = build_color_map(tmp_src, BRAND_COLORS)
    print("  Found {} unique colors, {} non-neutral mapped".format(
        len(source_colors), len(color_map)))
    print_color_map(color_map, source_colors, BRAND_COLORS)
    print("")

    # ---- Step 2: Load logo ----
    logo_png = None
    logo_png_data = None
    if logo_file and os.path.exists(logo_file):
        print("--- Step 2: Loading logo ---")
        logo_result = load_logo_png(logo_file)
        if logo_result:
            logo_png = logo_result  # (bytes, w, h)
            logo_png_data = logo_result[0]
            print("  Logo: {}x{} ({} bytes PNG)".format(logo_result[1], logo_result[2], len(logo_result[0])))
    else:
        print("--- Step 2: No logo file provided, skipping ---")
    print("")

    # ---- Step 3: Find logo images to replace ----
    print("--- Step 3: Finding logo images ---")
    logo_images = find_logo_images(tmp_src)
    client_logos = find_client_logo_images(tmp_src, OLD_CLIENT_NAMES)
    # Merge
    for k, v in client_logos.items():
        if k not in logo_images:
            logo_images[k] = v

    if logo_images:
        print("  Logo images to replace:")
        for path, desc in sorted(logo_images.items()):
            print("    {} - {}".format(path, desc))
    else:
        print("  No logo images identified")
    print("")

    # ---- Step 4: Pass 1 - python-pptx API ----
    print("--- Step 4: Pass 1 (python-pptx API) ---")
    p1_stats = pass1_pptx_api(
        tmp_src, tmp_p1, color_map, logo_png,
        OLD_CLIENT_NAMES, NEW_CLIENT_NAME, EXTRA_TEXT_REPLACEMENTS,
        BRAND_COLORS, THEME_NAME,
    )
    print("  srgbClr recolored: {}".format(p1_stats["recolor"]))
    print("  Text replacements: {}".format(p1_stats["text"]))
    print("  Logo group removed: {}".format(p1_stats["logo_group_removed"]))
    print("  New logo added: {}".format(p1_stats["logo_added"]))
    print("")

    # ---- Step 5: Pass 2 - ZIP post-processing ----
    print("--- Step 5: Pass 2 (ZIP post-processing) ---")
    p2_stats = pass2_zip_postprocess(
        tmp_p1, tmp_p2, color_map, logo_images, logo_png_data,
        OLD_CLIENT_NAMES, NEW_CLIENT_NAME, EXTRA_TEXT_REPLACEMENTS,
        BRAND_COLORS, THEME_NAME,
    )
    print("  Theme files patched: {}".format(p2_stats["theme"]))
    print("  XML/RELS files updated: {}".format(p2_stats["xml"]))
    print("  SVG files recolored: {}".format(p2_stats["svg"]))
    print("  EMF files recolored: {}".format(p2_stats["emf"]))
    print("  Logo images replaced: {}".format(p2_stats["logos"]))
    print("  XML text replacements: {}".format(p2_stats["text_xml"]))
    print("")

    # ---- Step 6: Copy result to output ----
    print("--- Step 6: Saving output ---")
    try:
        shutil.copy2(tmp_p2, out)
    except PermissionError:
        # If output is locked (e.g. open in PowerPoint), try alternate name
        base, ext = os.path.splitext(out)
        alt = base + "_new" + ext
        print("  WARNING: '{}' is locked, saving as '{}'".format(os.path.basename(out), os.path.basename(alt)))
        shutil.copy2(tmp_p2, alt)
        out = alt

    shutil.rmtree(tmp_dir, ignore_errors=True)

    # ---- Verification ----
    file_size = os.path.getsize(out)
    raster_count = 0
    with zipfile.ZipFile(out, "r") as z:
        for f in z.namelist():
            if f.startswith("ppt/media/") and f.endswith((".png", ".jpg", ".jpeg", ".wdp")):
                raster_count += 1

    print("")
    print("=" * 60)
    print("DONE")
    print("=" * 60)
    print("  Output file: {}".format(out))
    print("  File size: {:,} bytes ({:.1f} MB)".format(file_size, file_size / 1024 / 1024))
    print("")
    print("  Pass 1 - Colors recolored: {}".format(p1_stats["recolor"]))
    print("  Pass 1 - Text replacements: {}".format(p1_stats["text"]))
    print("  Pass 1 - Logo group removed/added: {}/{}".format(
        p1_stats["logo_group_removed"], p1_stats["logo_added"]))
    print("  Pass 2 - Theme files patched: {}".format(p2_stats["theme"]))
    print("  Pass 2 - XML files updated: {}".format(p2_stats["xml"]))
    print("  Pass 2 - SVG files recolored: {}".format(p2_stats["svg"]))
    print("  Pass 2 - EMF files recolored: {}".format(p2_stats["emf"]))
    print("  Pass 2 - Logo images replaced: {}".format(p2_stats["logos"]))
    print("  Pass 2 - XML text replacements: {}".format(p2_stats["text_xml"]))
    print("  Raster images (not auto-recolorable): {}".format(raster_count))
    print("")
    print("  NOTE: Raster images (PNG/JPG/WDP) embedded as photos contain")
    print("  baked-in colors that cannot be changed via XML. To rebrand")
    print("  those, replace the source image files manually.")


if __name__ == "__main__":
    main()
