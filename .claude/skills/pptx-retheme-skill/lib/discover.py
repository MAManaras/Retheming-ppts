"""
Brand discovery module - extracts brand assets from client websites.
Uses Playwright for browser automation.
"""

import os
import re
import json
import logging
from datetime import datetime
from urllib.parse import urljoin, urlparse

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    sync_playwright = None

try:
    import requests
except ImportError:
    requests = None

from .colors import extract_colors_from_image

logger = logging.getLogger(__name__)


class BrandDiscovery:
    """Discovers brand assets from a website."""

    def __init__(self, url, client_name, project, output_dir=None):
        self.url = url
        self.client_name = client_name
        self.project = project
        # Root output: {project}/{client}/
        self.output_dir = output_dir or os.path.join(os.getcwd(), project, client_name)
        # Assets subfolder for non-image files
        self.assets_dir = os.path.join(self.output_dir, "assets")
        # Images subfolder under assets
        self.images_dir = os.path.join(self.assets_dir, "images")
        # Logo candidates under images
        self.candidates_dir = os.path.join(self.images_dir, "candidates")

        # Discovery results
        self.logo_candidates = []
        self.color_candidates = {}
        self.company_name_candidates = []
        self.page_html = None
        self.page_content = None

    def setup_directories(self):
        """Create output directories."""
        os.makedirs(self.output_dir, exist_ok=True)
        os.makedirs(self.assets_dir, exist_ok=True)
        os.makedirs(self.images_dir, exist_ok=True)
        os.makedirs(self.candidates_dir, exist_ok=True)

    def run_discovery(self):
        """
        Run the full discovery process.
        Returns dict with all discovered candidates.
        """
        if sync_playwright is None:
            raise ImportError(
                "Playwright is required for discovery. Install with:\n"
                "  pip install playwright\n"
                "  playwright install chromium"
            )

        self.setup_directories()

        log_path = os.path.join(self.assets_dir, "discovery.log")
        logging.basicConfig(
            filename=log_path,
            level=logging.INFO,
            format="%(asctime)s - %(levelname)s - %(message)s"
        )

        logger.info(f"Starting discovery for {self.url}")

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()

            try:
                # Navigate to website
                logger.info(f"Navigating to {self.url}")
                page.goto(self.url, wait_until="networkidle", timeout=30000)

                # Take screenshot
                screenshot_path = os.path.join(self.images_dir, "screenshot.png")
                page.screenshot(path=screenshot_path, full_page=False)
                logger.info(f"Screenshot saved: {screenshot_path}")

                # Get page content
                self.page_html = page.content()
                self.page_content = page.evaluate("() => document.body.innerText")

                # Extract candidates
                self._extract_company_names(page)
                self._extract_logo_candidates(page)
                self._extract_color_candidates(page)

            finally:
                browser.close()

        # Save discovery results
        self._save_results()

        return {
            "logos": self.logo_candidates,
            "colors": self.color_candidates,
            "company_names": self.company_name_candidates,
            "output_dir": self.output_dir
        }

    def _extract_company_names(self, page):
        """Extract company name candidates from page metadata."""
        candidates = []

        # Try og:site_name
        og_site = page.evaluate(
            "() => document.querySelector('meta[property=\"og:site_name\"]')?.content"
        )
        if og_site:
            candidates.append({"source": "og:site_name", "value": og_site.strip()})

        # Try title
        title = page.evaluate("() => document.title")
        if title:
            # Clean common suffixes
            clean_title = re.sub(r'\s*[\|\-\u2013\u2014].*$', '', title).strip()
            if clean_title and len(clean_title) < 50:
                candidates.append({"source": "title", "value": clean_title})

        # Try application-name
        app_name = page.evaluate(
            "() => document.querySelector('meta[name=\"application-name\"]')?.content"
        )
        if app_name:
            candidates.append({"source": "application-name", "value": app_name.strip()})

        # Fallback to domain
        domain = urlparse(self.url).netloc
        domain_name = domain.replace("www.", "").split(".")[0].title()
        candidates.append({"source": "domain", "value": domain_name})

        self.company_name_candidates = candidates
        logger.info(f"Found {len(candidates)} company name candidates")

    def _extract_logo_candidates(self, page):
        """Extract logo image candidates."""
        candidates = []

        # 1. Header images with "logo" in attributes
        logo_imgs = page.evaluate("""() => {
            const imgs = document.querySelectorAll('img');
            const results = [];
            imgs.forEach(img => {
                const attrs = (img.className + ' ' + img.id + ' ' + img.alt + ' ' + img.src).toLowerCase();
                if (attrs.includes('logo') || attrs.includes('brand')) {
                    results.push({
                        src: img.src,
                        alt: img.alt,
                        width: img.naturalWidth,
                        height: img.naturalHeight
                    });
                }
            });
            return results;
        }""")

        for img in logo_imgs:
            if img.get("src"):
                candidates.append({
                    "source": "img[logo]",
                    "url": img["src"],
                    "alt": img.get("alt", ""),
                    "size": f"{img.get('width', '?')}x{img.get('height', '?')}"
                })

        # 2. Favicon
        favicon = page.evaluate("""() => {
            const link = document.querySelector('link[rel*="icon"]');
            return link ? link.href : null;
        }""")
        if favicon:
            candidates.append({"source": "favicon", "url": favicon})

        # 3. Apple touch icon
        apple_icon = page.evaluate("""() => {
            const link = document.querySelector('link[rel="apple-touch-icon"]');
            return link ? link.href : null;
        }""")
        if apple_icon:
            candidates.append({"source": "apple-touch-icon", "url": apple_icon})

        # 4. Open Graph image
        og_image = page.evaluate("""() => {
            const meta = document.querySelector('meta[property="og:image"]');
            return meta ? meta.content : null;
        }""")
        if og_image:
            candidates.append({"source": "og:image", "url": og_image})

        # Download all candidates
        for i, candidate in enumerate(candidates):
            url = candidate.get("url")
            if url:
                filename = self._download_image(url, f"logo_{i}_{candidate['source']}")
                if filename:
                    candidate["local_file"] = filename

        self.logo_candidates = candidates
        logger.info(f"Found {len(candidates)} logo candidates")

    def _extract_color_candidates(self, page):
        """Extract color candidates from CSS and page elements."""
        colors = {}

        # 1. Theme color meta tag
        theme_color = page.evaluate("""() => {
            const meta = document.querySelector('meta[name="theme-color"]');
            return meta ? meta.content : null;
        }""")
        if theme_color:
            colors["theme_meta"] = self._normalize_color(theme_color)

        # 2. CSS variables
        css_vars = page.evaluate("""() => {
            const style = getComputedStyle(document.documentElement);
            const vars = {};
            const varNames = ['--primary', '--secondary', '--accent', '--brand',
                             '--primary-color', '--brand-color', '--main-color',
                             '--color-primary', '--color-brand'];
            varNames.forEach(name => {
                const value = style.getPropertyValue(name).trim();
                if (value) vars[name] = value;
            });
            return vars;
        }""")
        if css_vars:
            colors["css_variables"] = {k: self._normalize_color(v) for k, v in css_vars.items()}

        # 3. Header/nav background
        header_bg = page.evaluate("""() => {
            const header = document.querySelector('header, nav, [role="banner"]');
            if (header) {
                return getComputedStyle(header).backgroundColor;
            }
            return null;
        }""")
        if header_bg and header_bg != "rgba(0, 0, 0, 0)":
            colors["header_bg"] = self._normalize_color(header_bg)

        # 4. Link color
        link_color = page.evaluate("""() => {
            const link = document.querySelector('a');
            if (link) {
                return getComputedStyle(link).color;
            }
            return null;
        }""")
        if link_color:
            colors["link_color"] = self._normalize_color(link_color)

        # 5. Extract colors from logo images
        logo_colors = []
        for candidate in self.logo_candidates:
            local_file = candidate.get("local_file")
            if local_file:
                try:
                    img_path = os.path.join(self.candidates_dir, local_file)
                    extracted = extract_colors_from_image(img_path, num_colors=5)
                    logo_colors.extend(extracted)
                except Exception as e:
                    logger.warning(f"Failed to extract colors from {local_file}: {e}")

        if logo_colors:
            colors["from_logo"] = list(set(logo_colors))[:10]

        self.color_candidates = colors

        # Save colors to JSON
        colors_path = os.path.join(self.assets_dir, "colors.json")
        with open(colors_path, "w") as f:
            json.dump(colors, f, indent=2)

        logger.info(f"Extracted colors from {len(colors)} sources")

    def _normalize_color(self, color_str):
        """Normalize a color string to hex format."""
        if not color_str:
            return None

        color_str = color_str.strip()

        # Already hex
        if color_str.startswith("#"):
            hex_val = color_str[1:].upper()
            if len(hex_val) == 3:
                hex_val = "".join(c * 2 for c in hex_val)
            return hex_val if len(hex_val) == 6 else None

        # RGB/RGBA format
        rgb_match = re.match(r'rgba?\((\d+),\s*(\d+),\s*(\d+)', color_str)
        if rgb_match:
            r, g, b = int(rgb_match.group(1)), int(rgb_match.group(2)), int(rgb_match.group(3))
            return "{:02X}{:02X}{:02X}".format(r, g, b)

        return None

    def _download_image(self, url, prefix):
        """Download an image and save to candidates folder."""
        if requests is None:
            logger.warning("requests library not available, skipping download")
            return None

        try:
            # Make URL absolute
            full_url = urljoin(self.url, url)

            response = requests.get(full_url, timeout=10, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            })
            response.raise_for_status()

            # Determine extension
            content_type = response.headers.get("content-type", "")
            if "svg" in content_type:
                ext = ".svg"
            elif "png" in content_type:
                ext = ".png"
            elif "jpeg" in content_type or "jpg" in content_type:
                ext = ".jpg"
            elif "ico" in content_type:
                ext = ".ico"
            elif "webp" in content_type:
                ext = ".webp"
            else:
                # Try to get from URL
                ext = os.path.splitext(urlparse(url).path)[1] or ".png"

            filename = f"{prefix}{ext}".replace(" ", "_").replace(":", "")
            filepath = os.path.join(self.candidates_dir, filename)

            with open(filepath, "wb") as f:
                f.write(response.content)

            logger.info(f"Downloaded: {filename} ({len(response.content)} bytes)")
            return filename

        except Exception as e:
            logger.warning(f"Failed to download {url}: {e}")
            return None

    def _save_results(self):
        """Save discovery results summary."""
        summary = {
            "url": self.url,
            "client_name": self.client_name,
            "discovered_at": datetime.now().isoformat(),
            "company_names": self.company_name_candidates,
            "logos": self.logo_candidates,
            "colors": self.color_candidates
        }

        summary_path = os.path.join(self.assets_dir, "discovery_summary.json")
        with open(summary_path, "w", encoding="utf-8") as f:
            json.dump(summary, f, indent=2, ensure_ascii=False)

        logger.info(f"Discovery summary saved: {summary_path}")


def discover_brand(url, client_name, project, output_dir=None):
    """
    Convenience function to run brand discovery.

    Args:
        url: Website URL to discover brand from
        client_name: Name to use for the client folder
        project: Project folder name (derived from source PPTX)
        output_dir: Base directory for output (default: ./{project}/{client_name})

    Returns:
        Dict with discovery results
    """
    discovery = BrandDiscovery(url, client_name, project, output_dir)
    return discovery.run_discovery()
