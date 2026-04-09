#!/usr/bin/env python3
"""
=============================================================================
PPTX RETHEMER - Auto-discover brand assets and rebrand PowerPoint presentations
=============================================================================

Usage:
  # Phase 1: Discover brand from client website (interactive)
  python retheme_pptx.py discover https://www.client.com --client clientname

  # Phase 2: Retheme a PPTX with discovered brand
  python retheme_pptx.py retheme --client clientname --source input.pptx --output out.pptx

  # Preview changes without modifying files
  python retheme_pptx.py retheme --client clientname --source input.pptx --output out.pptx --dry-run

  # Use explicit config file instead of client folder
  python retheme_pptx.py retheme --config path/to/config.json --source input.pptx --output out.pptx

Requirements:
  pip install python-pptx lxml Pillow requests playwright
  playwright install chromium

=============================================================================
"""

import argparse
import json
import os
import sys
import shutil

# Add lib to path
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)

from lib.config import (
    load_config, validate_config, save_config,
    get_client_config_path, create_default_config, normalize_colors
)
from lib.colors import format_color_preview, hex_to_rgb, rgb_luminance


def validate_workdir():
    """Verify we're running from a valid pptx-retheme workspace."""
    cwd = os.getcwd()
    markers = [
        os.path.join(cwd, "pyproject.toml"),
        os.path.join(cwd, ".claude", "skills", "pptx-retheme-skill"),
    ]
    if not any(os.path.exists(m) for m in markers):
        print("ERROR: Must run from pptx-retheme workspace root")
        print(f"  Current directory: {cwd}")
        print("  Expected: directory containing pyproject.toml or .claude/skills/pptx-retheme-skill")
        sys.exit(1)


def derive_project_name(pptx_path):
    """
    Read a PPTX file and derive an appropriate project folder name.

    Extracts text from first few slides to understand the presentation topic,
    then creates a kebab-case folder name.
    """
    try:
        from pptx import Presentation
    except ImportError:
        # Fallback to filename-based naming
        basename = os.path.splitext(os.path.basename(pptx_path))[0]
        return _slugify(basename)

    try:
        prs = Presentation(pptx_path)

        # Extract text from first 3 slides
        texts = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text = shape.text.strip()
                    # Skip legal notices and boilerplate
                    if any(skip in text.lower() for skip in ["legal notice", "disclaimer", "copyright", "confidential"]):
                        continue
                    texts.append(text)
                    if len(texts) >= 5:
                        break
            if len(texts) >= 5:
                break

        # First substantial text is usually the title
        for text in texts:
            # Skip dates, numbers, short labels
            if len(text) > 5 and not text.replace("/", "").replace("-", "").isdigit():
                # Clean and slugify
                return _slugify(text)

        # Fallback to filename
        basename = os.path.splitext(os.path.basename(pptx_path))[0]
        return _slugify(basename)

    except Exception:
        # Fallback to filename
        basename = os.path.splitext(os.path.basename(pptx_path))[0]
        return _slugify(basename)


def _slugify(text):
    """Convert text to a kebab-case folder name."""
    import re
    # Lowercase
    text = text.lower()
    # Remove special chars, keep alphanumeric and spaces
    text = re.sub(r'[^a-z0-9\s-]', '', text)
    # Replace spaces with hyphens
    text = re.sub(r'\s+', '-', text)
    # Remove multiple hyphens
    text = re.sub(r'-+', '-', text)
    # Trim hyphens from ends
    text = text.strip('-')
    # Limit length
    if len(text) > 50:
        text = text[:50].rsplit('-', 1)[0]
    return text or "project"


def detect_source_client(pptx_path):
    """
    Detect the original client name from a PPTX file.

    This identifies who the document was made FOR (the client),
    not who created it (the consulting firm).

    Looks in filename first, then content for client indicators.
    Returns a slugified client name suitable for folder naming.
    """
    import re

    # First try: Extract from filename
    # Patterns like "ClientName Proposal", "ClientName_Template", etc.
    basename = os.path.splitext(os.path.basename(pptx_path))[0]

    # Remove common suffixes
    clean_name = re.sub(r'\s*(proposal|template|deck|presentation|v?\d+\.?\d*)\s*', ' ', basename, flags=re.IGNORECASE)
    clean_name = clean_name.strip()

    if clean_name and len(clean_name) > 2:
        return _slugify(clean_name)

    # Second try: Look in PPTX content
    try:
        from pptx import Presentation
        prs = Presentation(pptx_path)

        # Look for "for [Client]" or "[Client] Project" patterns in first slides
        for slide in list(prs.slides)[:5]:
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text = shape.text.strip()
                    # Skip legal notices
                    if "legal notice" in text.lower() or "disclaimer" in text.lower():
                        continue
                    # Look for client indicators
                    match = re.search(r'(?:for|client[:\s]+|prepared for)\s+([A-Z][A-Za-z\s]{2,30})', text, re.IGNORECASE)
                    if match:
                        return _slugify(match.group(1).strip())

    except Exception:
        pass

    # Fallback to filename-based
    return _slugify(basename) or "original"


def print_header(title):
    """Print a section header."""
    print("")
    print("=" * 60)
    print(title)
    print("=" * 60)


def print_section(title):
    """Print a subsection header."""
    print("")
    print(f"--- {title} ---")


def cmd_discover(args):
    """Run brand discovery from a website."""
    validate_workdir()
    from lib.discover import discover_brand

    print_header("PPTX RETHEMER - Brand Discovery")
    print(f"URL: {args.url}")
    print(f"Client: {args.client}")
    print(f"Project: {args.project}")

    # Run discovery
    print_section("Extracting brand assets")
    try:
        results = discover_brand(args.url, args.client, args.project)
    except ImportError as e:
        print(f"\nERROR: {e}")
        print("\nTo use discovery, install Playwright:")
        print("  pip install playwright requests")
        print("  playwright install chromium")
        return 1

    output_dir = results["output_dir"]
    print(f"\nAssets saved to: {output_dir}")

    # Show what was found
    print_section("Company Name Candidates")
    for i, candidate in enumerate(results["company_names"], 1):
        print(f"  {i}. [{candidate['source']}] {candidate['value']}")

    print_section("Logo Candidates")
    for i, logo in enumerate(results["logos"], 1):
        local = logo.get("local_file", "not downloaded")
        print(f"  {i}. [{logo['source']}] {local}")

    print_section("Color Candidates")
    colors = results["colors"]
    if colors.get("theme_meta"):
        print(f"  Theme meta: #{colors['theme_meta']}")
    if colors.get("css_variables"):
        for var, val in colors["css_variables"].items():
            print(f"  CSS {var}: #{val}")
    if colors.get("header_bg"):
        print(f"  Header background: #{colors['header_bg']}")
    if colors.get("from_logo"):
        print(f"  From logo: {', '.join('#' + c for c in colors['from_logo'][:5])}")

    # Build suggested colors list for auto-select
    suggested = []
    if colors.get("theme_meta") and colors["theme_meta"] not in suggested:
        suggested.append(colors["theme_meta"])
    if colors.get("from_logo"):
        for c in colors["from_logo"][:5]:
            if c not in suggested:
                suggested.append(c)
    if colors.get("css_variables"):
        for val in colors["css_variables"].values():
            if val and val not in suggested:
                suggested.append(val)

    # Determine mode: CLI override > auto > interactive
    is_auto = args.auto
    is_interactive = not is_auto and not any([args.name, args.logo_index is not None, args.colors])

    if is_interactive:
        print_section("Interactive Selection")

    # === SELECT COMPANY NAME ===
    if args.name:
        client_name = args.name
        print(f"\n  Company name (override): {client_name}")
    elif is_auto:
        client_name = results["company_names"][0]["value"] if results["company_names"] else args.client
        print(f"\n  Company name (auto): {client_name}")
    else:
        print("\nSelect company name:")
        for i, candidate in enumerate(results["company_names"], 1):
            print(f"  {i}. {candidate['value']}")
        print(f"  {len(results['company_names']) + 1}. Enter custom name")

        while True:
            try:
                choice = input("\nChoice [1]: ").strip() or "1"
                idx = int(choice) - 1
                if idx == len(results["company_names"]):
                    client_name = input("Enter company name: ").strip()
                elif 0 <= idx < len(results["company_names"]):
                    client_name = results["company_names"][idx]["value"]
                else:
                    print("Invalid choice")
                    continue
                break
            except (ValueError, KeyboardInterrupt):
                print("\nAborted")
                return 1
        print(f"  Selected: {client_name}")

    # === SELECT LOGO ===
    logo_file = None
    if args.logo_index is not None:
        if args.logo_index == -1:
            logo_file = None
            print(f"  Logo (override): Skipped")
        elif 0 <= args.logo_index < len(results["logos"]):
            local = results["logos"][args.logo_index].get("local_file")
            if local:
                logo_file = os.path.join(output_dir, local)
            print(f"  Logo (override): index {args.logo_index}")
        else:
            print(f"  WARNING: Logo index {args.logo_index} out of range, skipping")
    elif is_auto:
        # Auto-select first valid logo
        for logo in results["logos"]:
            local = logo.get("local_file")
            if local:
                logo_file = os.path.join(output_dir, "assets", "images", "candidates", local)
                print(f"  Logo (auto): {local}")
                break
        if not logo_file:
            print(f"  Logo (auto): None found")
    else:
        print("\nSelect logo:")
        for i, logo in enumerate(results["logos"], 1):
            local = logo.get("local_file", "N/A")
            print(f"  {i}. {local}")
        print(f"  {len(results['logos']) + 1}. Skip (no logo)")
        print(f"  {len(results['logos']) + 2}. Enter custom path")

        while True:
            try:
                choice = input(f"\nChoice [1]: ").strip() or "1"
                idx = int(choice) - 1
                if idx == len(results["logos"]):
                    logo_file = None
                elif idx == len(results["logos"]) + 1:
                    logo_file = input("Enter logo path: ").strip()
                elif 0 <= idx < len(results["logos"]):
                    local = results["logos"][idx].get("local_file")
                    if local:
                        logo_file = os.path.join(output_dir, "assets", "images", "candidates", local)
                else:
                    print("Invalid choice")
                    continue
                break
            except (ValueError, KeyboardInterrupt):
                print("\nAborted")
                return 1

    # Copy logo to standard location in images folder
    if logo_file and os.path.exists(logo_file):
        dest = os.path.join(output_dir, "assets", "images", "logo.png")
        if logo_file != dest:
            shutil.copy2(logo_file, dest)
        logo_file = "images/logo.png"  # Relative to assets folder
        if is_interactive:
            print(f"  Selected: {logo_file}")
    elif is_interactive and not logo_file:
        print("  Skipped")

    # === SELECT COLORS ===
    if args.colors:
        brand_colors = [c.strip().lstrip("#").upper() for c in args.colors.split(",")]
        brand_colors = [c for c in brand_colors if c]
        print(f"  Colors (override): {', '.join('#' + c for c in brand_colors)}")
    elif is_auto:
        brand_colors = suggested[:2] if len(suggested) >= 2 else ["000000", "FFFFFF"]
        print(f"  Colors (auto): {', '.join('#' + c for c in brand_colors)}")
    else:
        print("\nSelect brand colors (enter hex codes separated by comma, min 2):")
        if suggested:
            print(f"  Suggested: {', '.join(suggested[:6])}")

        while True:
            try:
                default = ", ".join(suggested[:2]) if len(suggested) >= 2 else ""
                choice = input(f"\nColors [{default}]: ").strip() or default
                brand_colors = [c.strip().lstrip("#").upper() for c in choice.split(",")]
                brand_colors = [c for c in brand_colors if c]

                if len(brand_colors) < 2:
                    print("Need at least 2 colors")
                    continue

                valid = True
                for c in brand_colors:
                    if len(c) != 6 or not all(ch in "0123456789ABCDEF" for ch in c):
                        print(f"Invalid hex color: {c}")
                        valid = False
                if valid:
                    break
            except KeyboardInterrupt:
                print("\nAborted")
                return 1
        print(f"  Selected: {', '.join('#' + c for c in brand_colors)}")

    # === TEXT REPLACEMENTS ===
    if args.text_replace:
        text_replacements = {}
        for pair in args.text_replace.split(","):
            if "->" in pair:
                old, new = pair.split("->", 1)
                text_replacements[old.strip()] = new.strip()
        print(f"  Text replacements (override): {len(text_replacements)}")
    elif is_auto:
        text_replacements = {}
        print(f"  Text replacements (auto): None")
    else:
        print("\nEnter text to replace (old -> new). Press Enter when done.")
        print("  Example: Accenture -> ClientName")

        text_replacements = {}
        while True:
            try:
                line = input("  Replacement: ").strip()
                if not line:
                    break
                if " -> " in line:
                    old, new = line.split(" -> ", 1)
                    text_replacements[old.strip()] = new.strip()
                    print(f"    Added: '{old.strip()}' -> '{new.strip()}'")
                else:
                    print("    Format: old text -> new text")
            except KeyboardInterrupt:
                break

    # === LOGO KEYWORDS ===
    if args.logo_keywords:
        logo_keywords = [k.strip() for k in args.logo_keywords.split(",") if k.strip()]
        print(f"  Logo keywords (override): {', '.join(logo_keywords)}")
    elif is_auto:
        logo_keywords = ["logo"]
        print(f"  Logo keywords (auto): {', '.join(logo_keywords)}")
    else:
        print("\nEnter logo detection keywords (comma-separated):")
        print("  These help identify logos in the source PPTX to replace")
        default_keywords = "logo, acc_, accenture"
        keywords_input = input(f"  Keywords [{default_keywords}]: ").strip() or default_keywords
        logo_keywords = [k.strip() for k in keywords_input.split(",") if k.strip()]

    # Build config
    config = {
        "client_name": client_name,
        "website": args.url,
        "brand_colors": brand_colors,
        "logo_file": logo_file,
        "theme_name": client_name,
        "text_replacements": text_replacements,
        "logo_keywords": logo_keywords,
        "notes": f"Discovered from {args.url}"
    }

    # Save config to assets folder
    config_path = os.path.join(output_dir, "assets", "config.json")
    save_config(config, config_path)

    print_section("Configuration Saved")
    print(f"  Config: {config_path}")
    print(f"  Client: {client_name}")
    print(f"  Colors: {', '.join('#' + c for c in brand_colors)}")
    print(f"  Logo: {logo_file or 'None'}")
    print(f"  Text replacements: {len(text_replacements)}")

    print("\nNext step:")
    print(f"  python retheme_pptx.py retheme --project {args.project} --client {args.client} --source INPUT.pptx --output OUTPUT.pptx")

    return 0


def cmd_retheme(args):
    """Run PPTX retheming."""
    validate_workdir()
    from lib.retheme import retheme_pptx, scan_source_colors, find_logo_images
    from lib.colors import build_color_map

    print_header("PPTX RETHEMER - Retheme")
    print(f"Project: {args.project}")

    # Load config
    if args.config:
        config_path = args.config
    elif args.client:
        config_path = get_client_config_path(args.client, project=args.project)
    else:
        print("ERROR: Must specify --client or --config")
        return 1

    if not os.path.exists(config_path):
        print(f"ERROR: Config not found: {config_path}")
        if args.client:
            print(f"\nRun discovery first:")
            print(f"  python retheme_pptx.py discover https://www.client.com --client {args.client} --project {args.project}")
        return 1

    print(f"Config: {config_path}")
    config = load_config(config_path)

    # Validate config
    errors = validate_config(config)
    if errors:
        print("\nConfig validation errors:")
        for err in errors:
            print(f"  - {err}")
        return 1

    # Check source file
    if not os.path.exists(args.source):
        print(f"ERROR: Source file not found: {args.source}")
        return 1

    print(f"Source: {args.source}")
    print(f"Output: {args.output}")
    print(f"Client: {config.get('client_name', 'Unknown')}")

    if args.dry_run:
        print("\n*** DRY RUN - No files will be modified ***")

    # Run retheme
    try:
        results = retheme_pptx(
            args.source,
            args.output,
            config,
            dry_run=args.dry_run
        )
    except ImportError as e:
        print(f"\nERROR: {e}")
        return 1
    except Exception as e:
        print(f"\nERROR: {e}")
        return 1

    # Show analysis
    analysis = results.get("analysis", {})

    print_section("Color Analysis")
    print(f"  Total colors in source: {analysis.get('total_colors', 0)}")
    print(f"  Colors to remap: {analysis.get('colors_to_remap', 0)}")

    if args.verbose and analysis.get("color_map"):
        print("\n  Color mapping:")
        brand_colors = normalize_colors(config.get("brand_colors", []))
        brand_lum = {c: rgb_luminance(*hex_to_rgb(c)) for c in brand_colors}

        for old, new in sorted(analysis["color_map"].items()):
            old_lum = rgb_luminance(*hex_to_rgb(old))
            new_lum = brand_lum.get(new, 0)
            print(f"    #{old} (L={old_lum:.2f}) -> #{new} (L={new_lum:.2f})")

    print_section("Logo Analysis")
    logos = analysis.get("logos_found", {})
    if logos:
        print(f"  Logos to replace: {len(logos)}")
        for path, desc in logos.items():
            print(f"    {path} - {desc}")
    else:
        print("  No logos identified")

    if analysis.get("new_logo"):
        print(f"  New logo: {analysis['new_logo']['file']} ({analysis['new_logo']['size']})")

    print_section("Text Replacements")
    text_repls = analysis.get("text_replacements", {})
    if text_repls:
        for old, new in text_repls.items():
            print(f"  '{old}' -> '{new}'")
    else:
        print("  None configured")

    if args.dry_run:
        print_section("Dry Run Complete")
        print("  No files were modified.")
        print(f"\n  To apply changes, run without --dry-run")
        return 0

    # Show results
    print_section("Pass 1 Results (python-pptx)")
    p1 = results.get("pass1", {})
    print(f"  Colors recolored: {p1.get('recolor', 0)}")
    print(f"  Text replacements: {p1.get('text', 0)}")
    print(f"  Logo group removed: {p1.get('logo_group_removed', False)}")
    print(f"  New logo added: {p1.get('logo_added', False)}")

    print_section("Pass 2 Results (ZIP post-processing)")
    p2 = results.get("pass2", {})
    print(f"  Theme files patched: {p2.get('theme', 0)}")
    print(f"  XML files updated: {p2.get('xml', 0)}")
    print(f"  SVG files recolored: {p2.get('svg', 0)}")
    print(f"  EMF files recolored: {p2.get('emf', 0)}")
    print(f"  Logo images replaced: {p2.get('logos', 0)}")
    print(f"  XML text replacements: {p2.get('text_xml', 0)}")

    print_section("Complete")
    print(f"  Output: {results.get('output', args.output)}")

    return 0


def cmd_init(args):
    """Initialize a client config manually (without discovery)."""
    validate_workdir()
    print_header("PPTX RETHEMER - Initialize Client")
    print(f"Project: {args.project}")
    print(f"Client: {args.client}")

    client_dir = os.path.join(os.getcwd(), args.project, args.client)
    assets_dir = os.path.join(client_dir, "assets")
    config_path = os.path.join(assets_dir, "config.json")

    if os.path.exists(config_path) and not args.force:
        print(f"Config already exists: {config_path}")
        print("Use --force to overwrite")
        return 1

    os.makedirs(assets_dir, exist_ok=True)

    config = create_default_config(args.client)
    config["brand_colors"] = ["000000", "FFFFFF"]  # Placeholder
    config["notes"] = "Created manually - edit brand_colors and other fields"

    save_config(config, config_path)

    print(f"Created: {config_path}")
    print("\nEdit the config file to set:")
    print("  - brand_colors: At least 2 hex colors (without #)")
    print("  - logo_file: Path to logo image (optional)")
    print("  - text_replacements: Old text -> new text mappings")
    print("  - logo_keywords: Keywords to identify logos in source PPTX")

    return 0


def main():
    parser = argparse.ArgumentParser(
        description="PPTX Rethemer - Auto-discover brand assets and rebrand PowerPoint presentations",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Discover brand from website
  python retheme_pptx.py discover https://www.piraeus.gr --client piraeus

  # Retheme a PPTX
  python retheme_pptx.py retheme --client piraeus --source input.pptx --output out.pptx

  # Preview changes
  python retheme_pptx.py retheme --client piraeus --source input.pptx --output out.pptx --dry-run

  # Initialize client manually (without discovery)
  python retheme_pptx.py init --client myclient
        """
    )

    subparsers = parser.add_subparsers(dest="command", help="Command to run")

    # Discover command
    discover_parser = subparsers.add_parser(
        "discover",
        help="Discover brand assets from a client website"
    )
    discover_parser.add_argument("url", help="Client website URL")
    discover_parser.add_argument("--client", required=True, help="Client name (used for folder)")
    discover_parser.add_argument("--project", required=True,
        help="Project folder name (derived from source PPTX topic)")
    discover_parser.add_argument("--auto", action="store_true",
        help="Auto-select best options (non-interactive, for automation)")
    discover_parser.add_argument("--name",
        help="Override company name (skips selection)")
    discover_parser.add_argument("--logo-index", type=int,
        help="Select logo by index (0-based, -1 to skip)")
    discover_parser.add_argument("--colors",
        help="Brand colors as comma-separated hex (e.g., '1B3C3A,FFD900')")
    discover_parser.add_argument("--text-replace",
        help="Text replacements as 'Old->New,Old2->New2'")
    discover_parser.add_argument("--logo-keywords",
        help="Logo detection keywords, comma-separated")

    # Retheme command
    retheme_parser = subparsers.add_parser(
        "retheme",
        help="Retheme a PPTX file with a client's brand"
    )
    retheme_parser.add_argument("--client", help="Client name (loads ./{project}/{client}/config.json)")
    retheme_parser.add_argument("--project", required=True,
        help="Project folder name (where source PPTX lives)")
    retheme_parser.add_argument("--config", help="Explicit config file path")
    retheme_parser.add_argument("--source", required=True, help="Source PPTX file")
    retheme_parser.add_argument("--output", help="Output PPTX file (default: {project}/{client}/{Client}_{project}.pptx)")
    retheme_parser.add_argument("--dry-run", action="store_true", help="Preview changes without writing output")
    retheme_parser.add_argument("--verbose", "-v", action="store_true", help="Show detailed output")

    # Init command
    init_parser = subparsers.add_parser(
        "init",
        help="Initialize a client config manually"
    )
    init_parser.add_argument("--client", required=True, help="Client name")
    init_parser.add_argument("--project", required=True,
        help="Project folder name")
    init_parser.add_argument("--force", action="store_true", help="Overwrite existing config")

    args = parser.parse_args()

    if args.command == "discover":
        return cmd_discover(args)
    elif args.command == "retheme":
        return cmd_retheme(args)
    elif args.command == "init":
        return cmd_init(args)
    else:
        parser.print_help()
        return 0


if __name__ == "__main__":
    sys.exit(main())
