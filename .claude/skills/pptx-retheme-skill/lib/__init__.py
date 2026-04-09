# PPTX Rethemer Library
"""
Modules:
- config: Configuration loading and validation
- colors: Color extraction and manipulation
- retheme: Core PPTX retheming logic
- discover: Brand discovery from websites
"""

from .config import load_config, validate_config, save_config
from .colors import extract_colors_from_image, hex_to_rgb, rgb_luminance, is_neutral
