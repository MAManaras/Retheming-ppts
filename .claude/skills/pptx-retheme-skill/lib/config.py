"""
Configuration loading and validation for PPTX Rethemer.
"""

import json
import os
import re
from datetime import datetime


def load_config(config_path):
    """Load configuration from a JSON file."""
    if not os.path.exists(config_path):
        raise FileNotFoundError(f"Config file not found: {config_path}")

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    # Resolve relative paths in config relative to config file location
    config_dir = os.path.dirname(os.path.abspath(config_path))

    if config.get("logo_file") and not os.path.isabs(config["logo_file"]):
        config["logo_file"] = os.path.join(config_dir, config["logo_file"])

    return config


def validate_config(config):
    """
    Validate configuration and return list of errors.
    Returns empty list if valid.
    """
    errors = []

    # Required fields
    if "client_name" not in config or not config["client_name"]:
        errors.append("Missing required field: client_name")

    if "brand_colors" not in config:
        errors.append("Missing required field: brand_colors")
    elif not isinstance(config["brand_colors"], list):
        errors.append("brand_colors must be a list")
    elif len(config["brand_colors"]) < 2:
        errors.append("brand_colors must have at least 2 colors")
    else:
        for i, color in enumerate(config["brand_colors"]):
            color = str(color).lstrip("#").upper()
            if not re.match(r'^[0-9A-Fa-f]{6}$', color):
                errors.append(f"Invalid hex color at brand_colors[{i}]: '{color}' (must be 6 hex chars, no #)")

    # Optional file checks
    if config.get("logo_file"):
        if not os.path.exists(config["logo_file"]):
            errors.append(f"Logo file not found: {config['logo_file']}")

    # Validate text_replacements if present
    if "text_replacements" in config:
        if not isinstance(config["text_replacements"], dict):
            errors.append("text_replacements must be a dictionary")

    # Validate logo_keywords if present
    if "logo_keywords" in config:
        if not isinstance(config["logo_keywords"], list):
            errors.append("logo_keywords must be a list")

    return errors


def save_config(config, config_path):
    """Save configuration to a JSON file."""
    # Add timestamp if not present
    if "discovered_at" not in config:
        config["discovered_at"] = datetime.now().isoformat()

    config_dir = os.path.dirname(config_path)
    if config_dir and not os.path.exists(config_dir):
        os.makedirs(config_dir, exist_ok=True)

    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)


def get_client_config_path(client_name, project=None, base_dir=None):
    """Get the config path for a named client within a project.

    Structure: {base_dir}/{project}/{client}/assets/config.json
    """
    if base_dir is None:
        base_dir = os.getcwd()
    if project is None:
        raise ValueError("project is required for config path")
    return os.path.join(base_dir, project, client_name, "assets", "config.json")


def normalize_colors(colors):
    """Normalize color list - strip # prefix, uppercase."""
    return [c.lstrip("#").upper() for c in colors]


def create_default_config(client_name, website=None):
    """Create a default config structure."""
    return {
        "client_name": client_name,
        "website": website,
        "brand_colors": [],
        "logo_file": None,
        "theme_name": client_name,
        "text_replacements": {},
        "logo_keywords": ["logo"],
        "notes": ""
    }
