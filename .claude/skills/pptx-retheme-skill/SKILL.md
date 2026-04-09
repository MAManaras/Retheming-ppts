---
name: retheme-pptx
description: Use when the user wants to rebrand, retheme, or white-label a PowerPoint (.pptx) file for a different client - replacing colors, logos, client names, copyright text, and theme color schemes. Triggers on keywords like retheme, rebrand, white-label, change colors, replace logo, new client pptx.
---

# Retheme PPTX

## Overview

Two-phase tool to rebrand PowerPoint presentations:

1. **Discovery phase** - Auto-extract brand assets (logo, colors, company name) from client website
2. **Retheme phase** - Apply the brand to any PPTX file

## Folder Structure

Organized by **project** (source PPTX), with **client folders** for original and each rebrand:

```
{project}/                          # Named after PPTX content (e.g., "data-governance-proposal")
├── people-cert/                    # Original client (auto-detected from filename)
│   └── People Cert Proposal.pptx   # Keep original filename
├── ethniki/                        # Rebranded client folder
│   ├── Ethniki_proposal.pptx       # FINAL OUTPUT (only file at root)
│   └── assets/                     # All supporting files
│       ├── config.json             # Brand config
│       ├── colors.json             # Extracted colors
│       ├── discovery.log           # Discovery log
│       ├── discovery_summary.json
│       └── images/                 # ALL images in separate subfolder
│           ├── logo.png            # Selected logo
│           ├── screenshot.png      # Website screenshot
│           └── candidates/         # Downloaded logo options
│               ├── logo_0_favicon.png
│               └── logo_1_ogimage.jpg
```

**All folders are named after clients** - the original recipient and all rebrand targets.
**Only the final rebranded PPTX is at the client folder root** - all assets in `assets/` subfolder.

## Claude Invocation

**IMPORTANT:** Run all commands from the **repo root** directory.

### Step 1: Derive project and client names from PPTX
```python
# The skill reads the PPTX and derives folder names
from retheme_pptx import derive_project_name, detect_source_client
project = derive_project_name("path/to/proposal.pptx")      # e.g., "data-governance-proposal"
source_client = detect_source_client("path/to/proposal.pptx")  # e.g., "people-cert"
```

### Step 2: Discovery (new client)
```bash
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py discover "https://client.com" \
  --project data-governance-proposal \
  --client ethniki \
  --auto
```

### Step 3: Retheme
```bash
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py retheme \
  --project data-governance-proposal \
  --client ethniki \
  --source data-governance-proposal/source/Original.pptx \
  --output data-governance-proposal/ethniki/Ethniki_proposal.pptx
```

### Auto mode flags
| Flag | Description |
|------|-------------|
| `--project` | **Required.** Project folder name |
| `--client` | **Required.** Client name (folder within project) |
| `--auto` | Non-interactive, auto-select best options |
| `--name` | Override company name |
| `--logo-index` | Select logo by index (0-based, -1 to skip) |
| `--colors` | Comma-separated hex colors |
| `--text-replace` | Replacements as "Old->New,Old2->New2" |
| `--logo-keywords` | Comma-separated keywords |

## When to Use

- User wants to rebrand a `.pptx` for a different client
- User needs to change brand colors across an entire presentation
- User needs to swap logos and client names in a PPTX
- User mentions: retheme, rebrand, white-label, recolor, new client

**Not for:** Editing slide content/layout, creating presentations from scratch, PDF rebranding.

## Commands

### discover

Extract brand assets from a client website.

```bash
python retheme_pptx.py discover URL --project PROJECT --client CLIENT [--auto] [--name NAME] [--colors HEX,HEX]
```

**Process:**
1. Navigates to website with Playwright
2. Takes screenshot for reference
3. Downloads all logo candidates (header images, favicon, og:image)
4. Extracts color candidates (CSS variables, theme meta, logo colors)
5. Selects options (auto-select with `--auto`, or interactive prompts)
6. Saves final config to `./{project}/{client}/config.json`

**Modes:**
- `--auto` - Non-interactive, auto-selects best options (first logo, top colors)
- Without `--auto` - Interactive prompts for each selection
- Override flags (`--name`, `--colors`, etc.) take precedence over both

### retheme

Apply a brand to a PPTX file.

```bash
python retheme_pptx.py retheme --project PROJECT --client CLIENT --source INPUT.pptx --output OUTPUT.pptx [--dry-run] [--verbose]
```

**Options:**
- `--project PROJECT` - Project folder name
- `--client CLIENT` - Load config from `./{project}/{client}/config.json`
- `--config PATH` - Load explicit config file instead
- `--source` - Source PPTX file
- `--output` - Output PPTX file
- `--dry-run` - Preview changes without writing output
- `--verbose` - Show detailed color mapping

### init

Create a client config manually (without discovery).

```bash
python retheme_pptx.py init --project PROJECT --client CLIENT [--force]
```

Creates a template config at `./{project}/{client}/config.json` that you edit manually.

## Config Schema

```json
{
  "client_name": "Piraeus",
  "website": "https://www.piraeus.gr",
  "brand_colors": ["1B3C3A", "FFD900"],
  "logo_file": "logo.png",
  "theme_name": "Piraeus",
  "text_replacements": {
    "Ethniki Asfalistiki": "Piraeus",
    "Accenture": "Piraeus"
  },
  "logo_keywords": ["logo", "acc_", "accenture"],
  "notes": "Auto-discovered from website"
}
```

| Field | Required | Description |
|-------|----------|-------------|
| `client_name` | Yes | Company name for the new brand |
| `brand_colors` | Yes | At least 2 hex colors (no # prefix) |
| `logo_file` | No | Path to logo image (relative to config) |
| `theme_name` | No | PowerPoint theme name (defaults to client_name) |
| `text_replacements` | No | Dict of old->new text replacements |
| `logo_keywords` | No | Keywords to identify logos in source PPTX |

## How Retheming Works

### Color Mapping Algorithm

Colors are mapped by **luminance** (perceptual brightness):

```
Luminance = (0.2126*R + 0.7152*G + 0.0722*B) / 255
```

- Dark source colors -> darkest brand color
- Bright source colors -> brightest brand color
- Neutral colors (black, white, greys) are preserved
- Only exact brand colors are used - no invented tints/shades

### Two-Pass Architecture

**Pass 1 (python-pptx API):**
- Recolors all `<a:srgbClr>` elements in masters, layouts, slides, notes
- Removes old logo groups from master (detects via EMF metadata keywords)
- Adds new logo picture in same position
- Replaces text in runs, tables, grouped shapes, notes

**Pass 2 (ZIP post-processing):**
- Patches `<a:clrScheme>` in all theme XML files
- Replaces logo image blobs in ZIP structure
- String-replaces color hex values in XML/RELS files
- Recolors SVG files (hex and `rgb()` formats)
- Best-effort EMF color replacement

## Limitations

- **Raster images** (PNG/JPG photos) have baked-in colors and cannot be recolored - only replaced entirely
- **EMF color replacement** is best-effort text-based; binary color data may survive
- **Logo detection is heuristic** - may need manual review
- PowerPoint files with DRM or password protection are not supported

## Troubleshooting

| Issue | Solution |
|-------|----------|
| "Playwright not installed" | Run `pip install playwright && playwright install chromium` |
| Colors not changing | Check that brand_colors has at least 2 valid hex codes |
| Wrong logo replaced | Adjust `logo_keywords` in config to be more specific |
| Text not replaced | Add entries to `text_replacements` in config |
| Output file locked | Close PowerPoint; script auto-saves with `_new` suffix |

## Examples

### Rebrand proposal for Piraeus

```bash
# Derive project name from PPTX content
# (The skill does this automatically - reads title slide)

# Discover Piraeus brand
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py discover \
  https://www.piraeus.gr \
  --project data-governance-proposal \
  --client piraeus \
  --auto

# Preview changes
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py retheme \
  --project data-governance-proposal \
  --client piraeus \
  --source data-governance-proposal/source/Original.pptx \
  --output data-governance-proposal/piraeus/Piraeus_proposal.pptx \
  --dry-run

# Apply
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py retheme \
  --project data-governance-proposal \
  --client piraeus \
  --source data-governance-proposal/source/Original.pptx \
  --output data-governance-proposal/piraeus/Piraeus_proposal.pptx
```

### Add another client to same project

```bash
# Same source PPTX, different client
.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py discover \
  https://www.ethnikiasfalistiki.gr \
  --project data-governance-proposal \
  --client ethniki \
  --auto

.venv/bin/python .claude/skills/pptx-retheme-skill/retheme_pptx.py retheme \
  --project data-governance-proposal \
  --client ethniki \
  --source data-governance-proposal/source/Original.pptx \
  --output data-governance-proposal/ethniki/Ethniki_proposal.pptx
```
