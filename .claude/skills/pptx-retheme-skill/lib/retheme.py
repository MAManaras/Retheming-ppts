"""
Core PPTX retheming logic.
Extracted from the original retheme_pptx.py script.
"""

import zipfile
import re
import os
import shutil
import tempfile
from collections import Counter

try:
    from lxml import etree
except ImportError:
    etree = None

try:
    from pptx import Presentation
    from pptx.util import Emu
except ImportError:
    Presentation = None

try:
    from PIL import Image
except ImportError:
    Image = None

import io

from .colors import hex_to_rgb, rgb_luminance, is_neutral, build_color_map

# XML namespaces
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def check_dependencies():
    """Check that required dependencies are installed."""
    missing = []
    if etree is None:
        missing.append("lxml")
    if Presentation is None:
        missing.append("python-pptx")
    if Image is None:
        missing.append("Pillow")

    if missing:
        raise ImportError(
            f"Missing required dependencies: {', '.join(missing)}\n"
            f"Install with: pip install {' '.join(missing)}"
        )


def scan_source_colors(pptx_path):
    """
    Scan the source PPTX for all unique colors.
    Returns Counter of {hex_color: count}
    """
    source_colors = Counter()

    with zipfile.ZipFile(pptx_path, "r") as z:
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

    return source_colors


def load_logo_png(logo_path):
    """Load any image format and return PNG bytes."""
    if not logo_path or not os.path.exists(logo_path):
        return None
    img = Image.open(logo_path).convert("RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue(), img.width, img.height


def find_logo_images(pptx_path, logo_keywords=None):
    """
    Scan the source PPTX for images likely to be logos.
    Returns dict {media_path: description}
    """
    if logo_keywords is None:
        logo_keywords = ["logo"]

    logos = {}

    with zipfile.ZipFile(pptx_path, "r") as z:
        # Find all images referenced from masters and layouts
        master_layout_images = set()
        for item in z.namelist():
            if ("slideMaster" in item or "slideLayout" in item) and item.endswith(".rels"):
                content = z.read(item).decode("utf-8", errors="ignore")
                for m in re.finditer(r'Target="[^"]*/(image\d+\.\w+)"', content):
                    master_layout_images.add(m.group(1))

        # Check each master/layout image
        for img_name in master_layout_images:
            img_path = "ppt/media/" + img_name
            if img_path not in z.namelist():
                continue
            data = z.read(img_path)
            size = len(data)

            if img_name.endswith(".emf"):
                text_content = data.decode("utf-16-le", errors="ignore")
                if any(kw.lower() in text_content.lower() for kw in logo_keywords):
                    logos[img_path] = "Logo EMF (master/layout, keyword match)"
                elif size < 50000:
                    logos[img_path] = "Small EMF in master/layout"

            elif img_name.endswith(".png") and size < 250000:
                logos[img_path] = f"PNG in master/layout ({size} bytes)"

        # Scan slides for EMF images with logo keywords
        for item in z.namelist():
            if item.startswith("ppt/slides/_rels/") and item.endswith(".rels"):
                content = z.read(item).decode("utf-8", errors="ignore")
                for m in re.finditer(r'Target="[^"]*/(image\d+\.emf)"', content):
                    img_path = "ppt/media/" + m.group(1)
                    if img_path in z.namelist() and img_path not in logos:
                        data = z.read(img_path)
                        text_content = data.decode("utf-16-le", errors="ignore")
                        if any(kw.lower() in text_content.lower() for kw in logo_keywords):
                            logos[img_path] = "Logo EMF on slide (keyword match)"

    return logos


def find_client_logo_images(pptx_path, old_client_names, logo_keywords=None):
    """
    Find images that are likely the old client's logo.
    Returns {media_path: description}
    """
    if logo_keywords is None:
        logo_keywords = ["logo"]

    logos = {}
    tmp = os.path.join(tempfile.gettempdir(), "_client_logo_scan.pptx")
    shutil.copy2(pptx_path, tmp)

    try:
        prs = Presentation(tmp)

        for idx, slide in enumerate(prs.slides):
            # On the first slide, check all small images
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
                                        pname_norm = pname.lstrip("/")
                                        bsize = len(rel.target_part.blob)
                                        if bsize < 250000 and pname_norm not in logos:
                                            logos[pname_norm] = f"Slide 0 image ({bsize} bytes)"
                                    except Exception:
                                        pass
                    except Exception:
                        pass

            # On all slides, check EMF images for logo keywords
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
                                        if any(kw.lower() in emf_text.lower() for kw in logo_keywords):
                                            logos[pname_norm] = f"Logo EMF on slide {idx} (keyword match)"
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


def pass1_pptx_api(src_path, out_path, color_map, logo_png, text_replacements, brand_colors, theme_name, logo_keywords=None):
    """
    Pass 1: Use python-pptx + lxml to recolor and replace text/logos.
    """
    if logo_keywords is None:
        logo_keywords = ["logo"]

    prs = Presentation(src_path)
    stats = {"recolor": 0, "text": 0, "logo_group_removed": False, "logo_added": False}

    # Recolor srgbClr elements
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

    # Remove old logo group and add new logo
    if logo_png:
        logo_data, logo_w, logo_h = logo_png

        for master in prs.slide_masters:
            sp_tree = master.element.find(".//{%s}spTree" % P_NS)
            if sp_tree is None:
                continue

            groups_to_remove = []
            for shape in list(master.shapes):
                try:
                    if shape.shape_type == 6:  # Group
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
                                        if any(kw.lower() in emf_text.lower() for kw in logo_keywords):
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

                    # Add new logo picture
                    try:
                        logo_tmp = os.path.join(tempfile.gettempdir(), "_new_logo.png")
                        with open(logo_tmp, "wb") as f:
                            f.write(logo_data)

                        image_part, rId = master.part.get_or_add_image_part(logo_tmp)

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

                        try:
                            os.remove(logo_tmp)
                        except Exception:
                            pass
                    except Exception as e:
                        print(f"  WARNING: Could not add new logo to master: {e}")

    # Text replacement
    def replace_text_in_shape(shape):
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    original = run.text
                    new_text = original
                    for old_txt, new_txt in text_replacements.items():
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
                        for old_txt, new_txt in text_replacements.items():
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
                          text_replacements, brand_colors, theme_name):
    """
    Pass 2: ZIP post-processing for theme and remaining replacements.
    """
    stats = {"xml": 0, "svg": 0, "emf": 0, "text_xml": 0, "logos": 0, "theme": 0}

    # Build replacement lists
    xml_color_repls = []
    svg_hex_repls = []
    svg_rgb_repls = []

    for old_hex, new_hex in color_map.items():
        for case_old in [old_hex.upper(), old_hex.lower()]:
            xml_color_repls.append((f'val="{case_old}"', f'val="{new_hex.upper()}"'))
        for case_old in [old_hex.upper(), old_hex.lower()]:
            svg_hex_repls.append((f"#{case_old}", f"#{new_hex.upper()}"))
        r_old, g_old, b_old = hex_to_rgb(old_hex)
        r_new, g_new, b_new = hex_to_rgb(new_hex)
        svg_rgb_repls.append((f"rgb({r_old},{g_old},{b_old})", f"rgb({r_new},{g_new},{b_new})"))
        svg_rgb_repls.append((f"rgb({r_old}, {g_old}, {b_old})", f"rgb({r_new}, {g_new}, {b_new})"))

    xml_text_repls = []
    for old_txt, new_txt in text_replacements.items():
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

    theme_slots = {
        "dk2": dark,
        "accent1": dark,
        "accent2": bright,
        "hlink": dark,
        "folHlink": dark,
    }
    extras = [h for h, _ in sorted_brand[1:-1]] if len(sorted_brand) > 2 else []
    for i, slot in enumerate(["accent3", "accent4", "accent5", "accent6"]):
        if extras:
            theme_slots[slot] = extras[i % len(extras)]
        else:
            theme_slots[slot] = [dark, bright][i % 2]

    theme_clr_xml = f'<a:clrScheme xmlns:a="{A_NS}" name="{theme_name}">'
    theme_clr_xml += '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    theme_clr_xml += '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    for slot_name in ["dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
                       "accent5", "accent6", "hlink", "folHlink"]:
        if slot_name == "lt2":
            theme_clr_xml += '<a:lt2><a:srgbClr val="E6E6DC"/></a:lt2>'
        else:
            theme_clr_xml += f'<a:{slot_name}><a:srgbClr val="{theme_slots[slot_name]}"/></a:{slot_name}>'
    theme_clr_xml += "</a:clrScheme>"

    with zipfile.ZipFile(pptx_path, "r") as zin:
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.namelist():
                data = zin.read(item)

                # Replace logo images
                if item in logo_images and logo_png_data:
                    old_size = len(data)
                    data = logo_png_data
                    stats["logos"] += 1

                # Theme XML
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
                    for old_val, new_val in xml_color_repls:
                        new_content = new_content.replace(old_val, new_val)
                    data = new_content.encode("utf-8")

                # XML/RELS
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

                # SVG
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

                # EMF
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


def retheme_pptx(source_path, output_path, config, dry_run=False):
    """
    Main retheme function.

    Args:
        source_path: Path to source PPTX
        output_path: Path for output PPTX
        config: Configuration dict with brand_colors, text_replacements, etc.
        dry_run: If True, analyze but don't write output

    Returns:
        Dict with stats and analysis
    """
    check_dependencies()

    if not os.path.exists(source_path):
        raise FileNotFoundError(f"Source file not found: {source_path}")

    # Extract config
    brand_colors = [c.lstrip("#").upper() for c in config.get("brand_colors", [])]
    text_replacements = config.get("text_replacements", {})
    logo_file = config.get("logo_file")
    theme_name = config.get("theme_name", config.get("client_name", "Custom"))
    logo_keywords = config.get("logo_keywords", ["logo"])

    if len(brand_colors) < 2:
        raise ValueError("At least 2 brand colors required")

    # Work in temp directory
    tmp_dir = tempfile.mkdtemp(prefix="retheme_")
    tmp_src = os.path.join(tmp_dir, "source.pptx")
    tmp_p1 = os.path.join(tmp_dir, "pass1.pptx")
    tmp_p2 = os.path.join(tmp_dir, "pass2.pptx")
    shutil.copy2(source_path, tmp_src)

    results = {
        "source": source_path,
        "output": output_path,
        "dry_run": dry_run,
        "analysis": {},
        "pass1": {},
        "pass2": {}
    }

    try:
        # Analyze colors
        source_colors = scan_source_colors(tmp_src)
        color_map = build_color_map(source_colors, brand_colors)

        results["analysis"]["total_colors"] = len(source_colors)
        results["analysis"]["colors_to_remap"] = len(color_map)
        results["analysis"]["color_map"] = color_map

        # Find logos
        logo_images = find_logo_images(tmp_src, logo_keywords)
        client_logos = find_client_logo_images(tmp_src, list(text_replacements.keys()), logo_keywords)
        for k, v in client_logos.items():
            if k not in logo_images:
                logo_images[k] = v

        results["analysis"]["logos_found"] = logo_images
        results["analysis"]["text_replacements"] = text_replacements

        # Load new logo
        logo_png = None
        logo_png_data = None
        if logo_file and os.path.exists(logo_file):
            logo_result = load_logo_png(logo_file)
            if logo_result:
                logo_png = logo_result
                logo_png_data = logo_result[0]
                results["analysis"]["new_logo"] = {
                    "file": logo_file,
                    "size": f"{logo_result[1]}x{logo_result[2]}"
                }

        if dry_run:
            return results

        # Pass 1
        p1_stats = pass1_pptx_api(
            tmp_src, tmp_p1, color_map, logo_png,
            text_replacements, brand_colors, theme_name, logo_keywords
        )
        results["pass1"] = p1_stats

        # Pass 2
        p2_stats = pass2_zip_postprocess(
            tmp_p1, tmp_p2, color_map, logo_images, logo_png_data,
            text_replacements, brand_colors, theme_name
        )
        results["pass2"] = p2_stats

        # Copy to output
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        try:
            shutil.copy2(tmp_p2, output_path)
        except PermissionError:
            base, ext = os.path.splitext(output_path)
            alt = base + "_new" + ext
            shutil.copy2(tmp_p2, alt)
            results["output"] = alt

        results["success"] = True

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return results
