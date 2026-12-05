"""
Image Engine for AI Excel Product Studio.
Generates Etsy listing images, thumbnails, and marketing graphics.
"""

import io
import base64
import os
from typing import Dict, List, Any, Optional, Tuple
from pathlib import Path
from datetime import datetime
from dataclasses import dataclass
from enum import Enum

from PIL import Image, ImageDraw, ImageFont, ImageFilter, ImageEnhance, ImageColor
import colorsys

from config import get_theme, get_config, DESIGN_THEMES
from utils.helpers import rgb_to_hex, hex_to_rgb, adjust_color_brightness, image_to_base64, resize_image


class ImageType(Enum):
    """Types of marketing images."""
    MAIN_COVER = "main_cover"
    DASHBOARD_PREVIEW = "dashboard_preview"
    WORKSHEET_PREVIEW = "worksheet_preview"
    FEATURES_BENEFITS = "features_benefits"
    WHATS_INCLUDED = "whats_included"
    COMPATIBILITY = "compatibility"
    HOW_IT_WORKS = "how_it_works"
    PRODUCT_MOCKUP = "product_mockup"


class AspectRatio(Enum):
    """Supported aspect ratios."""
    RATIO_4_3 = (4, 3)
    RATIO_16_9 = (16, 9)
    RATIO_1_1 = (1, 1)

    def get_size(self, base_width: int = 2000) -> Tuple[int, int]:
        w, h = self.value
        return (base_width, int(base_width * h / w))


@dataclass
class ImageConfig:
    """Configuration for image generation."""
    image_type: ImageType
    width: int = 2000
    height: int = 1500
    theme_name: str = "Modern Professional"
    brand_name: str = "AI Excel Product Studio"
    product_title: str = ""
    subtitle: str = ""
    background: str = "solid"  # solid, gradient, pattern
    font_style: str = "modern"
    mockup_style: str = "laptop"  # laptop, tablet, frame, none
    include_watermark: bool = False


class ImageEngine:
    """Engine for generating marketing images and thumbnails."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.default_size = self.config.default_thumbnail_size
        self.fonts_dir = Path("assets/fonts")

    def generate_image(self, config: ImageConfig, workbook_data: Dict[str, Any] = None) -> Optional[str]:
        """Generate a marketing image based on configuration."""
        try:
            # Create base image
            img = Image.new('RGB', (config.width, config.height), color='white')
            draw = ImageDraw.Draw(img)

            # Get theme colors
            theme = get_theme(config.theme_name)
            colors = self._get_theme_colors(theme)

            # Apply background
            self._draw_background(draw, img.size, config, colors)

            # Dispatch to specific image type generator
            if config.image_type == ImageType.MAIN_COVER:
                self._generate_main_cover(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.DASHBOARD_PREVIEW:
                self._generate_dashboard_preview(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.WORKSHEET_PREVIEW:
                self._generate_worksheet_preview(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.FEATURES_BENEFITS:
                self._generate_features_benefits(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.WHATS_INCLUDED:
                self._generate_whats_included(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.COMPATIBILITY:
                self._generate_compatibility(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.HOW_IT_WORKS:
                self._generate_how_it_works(draw, img, config, colors, workbook_data)
            elif config.image_type == ImageType.PRODUCT_MOCKUP:
                self._generate_product_mockup(draw, img, config, colors, workbook_data)

            # Add branding
            self._add_branding(draw, img, config, colors)

            # Add watermark if requested
            if config.include_watermark:
                self._add_watermark(draw, img, config, colors)

            # Convert to base64
            return image_to_base64(img)

        except Exception as e:
            print(f"Image generation failed: {e}")
            return None

    def generate_all_listing_images(
        self,
        workbook_data: Dict[str, Any],
        brand_name: str = "AI Excel Product Studio",
        product_title: str = "",
        theme_name: str = "Modern Professional",
        sizes: Dict[str, Tuple[int, int]] = None
    ) -> Dict[str, str]:
        """Generate a complete set of Etsy listing images."""
        if sizes is None:
            sizes = {
                "main": (2000, 1500),
                "dashboard": (2000, 1500),
                "worksheet": (2000, 1500),
                "features": (2000, 1500),
                "included": (2000, 1500),
                "compatibility": (2000, 1500),
                "how_it_works": (2000, 1500),
                "mockup": (2000, 1500),
            }

        images = {}
        image_types = [
            (ImageType.MAIN_COVER, "Main_Thumbnail"),
            (ImageType.DASHBOARD_PREVIEW, "Dashboard_Preview"),
            (ImageType.WORKSHEET_PREVIEW, "Worksheets_Preview"),
            (ImageType.FEATURES_BENEFITS, "Features_Benefits"),
            (ImageType.WHATS_INCLUDED, "Whats_Included"),
            (ImageType.COMPATIBILITY, "Compatibility"),
            (ImageType.HOW_IT_WORKS, "How_It_Works"),
            (ImageType.PRODUCT_MOCKUP, "Product_Mockup"),
        ]

        for img_type, filename in image_types:
            width, height = sizes.get(filename.lower().replace('_', ''), (2000, 1500))
            config = ImageConfig(
                image_type=img_type,
                width=width,
                height=height,
                theme_name=theme_name,
                brand_name=brand_name,
                product_title=product_title or workbook_data.get('title', 'Excel Product'),
                subtitle=workbook_data.get('description', ''),
            )

            base64_img = self.generate_image(config, workbook_data)
            if base64_img:
                images[filename] = base64_img

        return images

    def _get_theme_colors(self, theme: Dict[str, Any]) -> Dict[str, str]:
        """Extract usable colors from theme."""
        return {
            "primary": theme.get("primary", "#1e3a5f"),
            "secondary": theme.get("secondary", "#2c5f8a"),
            "accent": theme.get("accent", "#00a86b"),
            "background": theme.get("background", "#f8fafc"),
            "surface": theme.get("surface", "#ffffff"),
            "text": theme.get("text", "#1e293b"),
            "text_secondary": theme.get("text_secondary", "#64748b"),
            "border": theme.get("border", "#e2e8f0"),
            "success": theme.get("success", "#059669"),
            "warning": theme.get("warning", "#d97706"),
            "error": theme.get("error", "#dc2626"),
        }

    def _load_font(self, size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
        """Load a font, with fallbacks."""
        font_names = [
            "assets/fonts/Inter-Bold.ttf" if bold else "assets/fonts/Inter-Regular.ttf",
            "assets/fonts/Roboto-Bold.ttf" if bold else "assets/fonts/Roboto-Regular.ttf",
            "arialbd.ttf" if bold else "arial.ttf",
            "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf",
        ]

        for font_path in font_names:
            try:
                return ImageFont.truetype(font_path, size)
            except Exception:
                continue

        return ImageFont.load_default()

    def _draw_background(self, draw: ImageDraw.Draw, size: Tuple[int, int], config: ImageConfig, colors: Dict[str, str]):
        """Draw background based on configuration."""
        width, height = size

        if config.background == "gradient":
            # Vertical gradient
            primary_rgb = ImageColor.getrgb(colors["primary"])
            secondary_rgb = ImageColor.getrgb(colors["secondary"])

            for y in range(height):
                ratio = y / height
                r = int(primary_rgb[0] * (1 - ratio) + secondary_rgb[0] * ratio)
                g = int(primary_rgb[1] * (1 - ratio) + secondary_rgb[1] * ratio)
                b = int(primary_rgb[2] * (1 - ratio) + secondary_rgb[2] * ratio)
                draw.line([(0, y), (width, y)], fill=(r, g, b))

        elif config.background == "pattern":
            # Subtle pattern
            bg_color = ImageColor.getrgb(colors["background"])
            pattern_color = adjust_color_brightness(colors["background"], 0.95)
            pattern_rgb = ImageColor.getrgb(pattern_color)

            draw.rectangle([0, 0, width, height], fill=bg_color)

            # Draw subtle dots
            spacing = 50
            for x in range(0, width, spacing):
                for y in range(0, height, spacing):
                    draw.ellipse([x, y, x + 2, y + 2], fill=pattern_rgb)

        else:
            # Solid background
            bg_color = ImageColor.getrgb(colors["background"])
            draw.rectangle([0, 0, width, height], fill=bg_color)

    def _generate_main_cover(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate main product cover image."""
        width, height = img.size

        # Title area
        title_font = self._load_font(72, bold=True)
        subtitle_font = self._load_font(36, bold=False)
        brand_font = self._load_font(28, bold=True)

        # Brand name at top
        brand_y = 80
        brand_text = config.brand_name.upper()
        brand_bbox = draw.textbbox((0, 0), brand_text, font=brand_font)
        brand_w = brand_bbox[2] - brand_bbox[0]
        draw.text(((width - brand_w) // 2, brand_y), brand_text, fill=colors["accent"], font=brand_font)

        # Main title
        title_text = config.product_title or "Professional Excel Workbook"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        title_y = brand_y + 60 + 20
        draw.text(((width - title_w) // 2, title_y), title_text, fill=colors["text"], font=title_font)

        # Subtitle
        if config.subtitle:
            subtitle_text = config.subtitle[:120]
            subtitle_bbox = draw.textbbox((0, 0), subtitle_text, font=subtitle_font)
            subtitle_w = subtitle_bbox[2] - subtitle_bbox[0]
            subtitle_y = title_y + 90
            draw.text(((width - subtitle_w) // 2, subtitle_y), subtitle_text, fill=colors["text_secondary"], font=subtitle_font)

        # Decorative accent line
        line_y = subtitle_y + 60 if config.subtitle else title_y + 120
        line_width = min(400, width // 3)
        line_x = (width - line_width) // 2
        draw.rectangle([line_x, line_y, line_x + line_width, line_y + 4], fill=colors["accent"])

        # Key features badges
        features = self._extract_features(workbook_data)
        badge_y = line_y + 50
        badge_font = self._load_font(24, bold=False)

        for i, feature in enumerate(features[:4]):
            badge_x = 100 + (i % 2) * (width // 2 - 50)
            badge_y_pos = badge_y + (i // 2) * 80

            # Badge background
            badge_text = f"✓ {feature}"
            badge_bbox = draw.textbbox((0, 0), badge_text, font=badge_font)
            badge_w = badge_bbox[2] - badge_bbox[0] + 40
            badge_h = 50

            draw.rounded_rectangle(
                [badge_x, badge_y_pos, badge_x + badge_w, badge_y_pos + badge_h],
                radius=25,
                fill=colors["surface"],
                outline=colors["border"],
                width=2
            )
            draw.text((badge_x + 20, badge_y_pos + 10), badge_text, fill=colors["text"], font=badge_font)

    def _generate_dashboard_preview(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate dashboard preview image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "Interactive Dashboard"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        # Draw mock dashboard
        dash_x = 80
        dash_y = 150
        dash_w = width - 160
        dash_h = height - 250

        # Dashboard background
        draw.rounded_rectangle(
            [dash_x, dash_y, dash_x + dash_w, dash_y + dash_h],
            radius=16,
            fill=colors["surface"],
            outline=colors["border"],
            width=2
        )

        # KPI cards
        kpi_data = workbook_data.get('kpis', [
            {"label": "Total Revenue", "value": "$127,450", "trend": "+12%"},
            {"label": "Active Users", "value": "2,847", "trend": "+8%"},
            {"label": "Conversion Rate", "value": "3.24%", "trend": "+0.3%"},
            {"label": "Avg Order Value", "value": "$87.50", "trend": "-2%"},
        ])

        card_w = (dash_w - 60) // 4
        card_h = 140
        kpi_font = self._load_font(20, bold=False)
        value_font = self._load_font(32, bold=True)
        trend_font = self._load_font(18, bold=False)

        for i, kpi in enumerate(kpi_data[:4]):
            x = dash_x + 20 + i * (card_w + 20)
            y = dash_y + 30

            # Card background
            draw.rounded_rectangle(
                [x, y, x + card_w, y + card_h],
                radius=12,
                fill=colors["background"],
                outline=colors["border"],
                width=1
            )

            # Label
            draw.text((x + 20, y + 15), kpi["label"], fill=colors["text_secondary"], font=kpi_font)

            # Value
            draw.text((x + 20, y + 45), kpi["value"], fill=colors["text"], font=value_font)

            # Trend
            trend_color = colors["success"] if kpi["trend"].startswith("+") else colors["error"]
            draw.text((x + 20, y + 95), kpi["trend"], fill=trend_color, font=trend_font)

        # Chart area
        chart_y = dash_y + card_h + 60
        chart_h = dash_h - card_h - 90

        draw.rounded_rectangle(
            [dash_x + 20, chart_y, dash_x + dash_w - 20, chart_y + chart_h],
            radius=12,
            fill=colors["background"],
            outline=colors["border"],
            width=1
        )

        # Draw mock chart bars
        chart_label = "Monthly Revenue Trend"
        chart_font = self._load_font(20, bold=True)
        draw.text((dash_x + 40, chart_y + 20), chart_label, fill=colors["text"], font=chart_font)

        # Mock bar chart
        bar_data = [65, 78, 82, 75, 90, 88, 95, 92, 87, 94, 98, 100]
        bar_w = (dash_w - 80) // len(bar_data)
        max_bar_h = chart_h - 80
        base_y = chart_y + chart_h - 40

        for i, val in enumerate(bar_data):
            x = dash_x + 40 + i * bar_w + bar_w // 4
            bar_h = int((val / 100) * max_bar_h)
            y = base_y - bar_h

            color = colors["accent"] if val >= 90 else colors["primary"]
            draw.rounded_rectangle(
                [x, y, x + bar_w // 2, base_y],
                radius=4,
                fill=color
            )

            # Month label
            month_font = self._load_font(12)
            months = ["J", "F", "M", "A", "M", "J", "J", "A", "S", "O", "N", "D"]
            draw.text((x + bar_w // 8, base_y + 5), months[i], fill=colors["text_secondary"], font=month_font)

    def _generate_worksheet_preview(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate worksheet preview image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "Clean, Organized Worksheets"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        # Worksheet tabs
        tabs = workbook_data.get('worksheets', [
            {"name": "Dashboard", "color": colors["primary"]},
            {"name": "Data Entry", "color": colors["secondary"]},
            {"name": "Reports", "color": colors["accent"]},
            {"name": "Settings", "color": colors["text_secondary"]},
        ])

        tab_y = 140
        tab_font = self._load_font(20, bold=True)
        tab_height = 45

        total_tab_width = sum(150 for _ in tabs)
        start_x = (width - total_tab_width) // 2

        for i, tab in enumerate(tabs):
            x = start_x + i * 150
            tab_color = tab.get("color", colors["primary"])
            tab_rgb = ImageColor.getrgb(tab_color)

            # Tab background
            draw.rounded_rectangle(
                [x, tab_y, x + 140, tab_y + tab_height],
                radius=8,
                fill=tab_rgb
            )

            # Tab text
            text = tab["name"][:12]
            text_bbox = draw.textbbox((0, 0), text, font=tab_font)
            text_w = text_bbox[2] - text_bbox[0]
            draw.text((x + (140 - text_w) // 2, tab_y + 8), text, fill="white", font=tab_font)

        # Worksheet grid
        grid_x = 80
        grid_y = tab_y + tab_height + 30
        grid_w = width - 160
        grid_h = height - grid_y - 50

        cols = 8
        rows = 12
        cell_w = grid_w // cols
        cell_h = grid_h // rows

        header_font = self._load_font(14, bold=True)
        cell_font = self._load_font(13, bold=False)

        # Headers
        headers = ["Date", "Category", "Item", "Quantity", "Unit Price", "Total", "Status", "Notes"]
        for col_idx, header in enumerate(headers):
            x = grid_x + col_idx * cell_w
            y = grid_y

            draw.rectangle(
                [x, y, x + cell_w, y + cell_h],
                fill=ImageColor.getrgb(colors["primary"]),
                outline=colors["border"]
            )

            text_bbox = draw.textbbox((0, 0), header, font=header_font)
            text_w = text_bbox[2] - text_bbox[0]
            draw.text((x + (cell_w - text_w) // 2, y + 8), header, fill="white", font=header_font)

        # Data rows
        sample_data = [
            ["2024-01-15", "Sales", "Product A", "10", "$29.99", "$299.90", "✓ Paid", ""],
            ["2024-01-16", "Sales", "Product B", "5", "$49.99", "$249.95", "✓ Paid", ""],
            ["2024-01-17", "Expense", "Software", "1", "$99.00", "$99.00", "Pending", "Annual"],
            ["2024-01-18", "Sales", "Product A", "3", "$29.99", "$89.97", "✓ Paid", ""],
            ["2024-01-19", "Sales", "Product C", "8", "$19.99", "$159.92", "✓ Paid", ""],
            ["2024-01-20", "Expense", "Ads", "1", "$500.00", "$500.00", "✓ Paid", ""],
        ]

        for row_idx, row_data in enumerate(sample_data):
            y = grid_y + (row_idx + 1) * cell_h
            bg = colors["background"] if row_idx % 2 == 0 else "white"

            for col_idx, cell_value in enumerate(row_data):
                x = grid_x + col_idx * cell_w

                draw.rectangle(
                    [x, y, x + cell_w, y + cell_h],
                    fill=bg,
                    outline=colors["border"]
                )

                text_color = colors["text"]
                if "✓" in str(cell_value):
                    text_color = colors["success"]
                elif "Pending" in str(cell_value):
                    text_color = colors["warning"]

                draw.text((x + 8, y + 5), str(cell_value)[:18], fill=text_color, font=cell_font)

        # Formula indicator
        formula_font = self._load_font(16, bold=False)
        draw.text((grid_x + 10, grid_y + grid_h - 30), "=SUM(F2:F7)  →  Auto-calculating formulas", fill=colors["accent"], font=formula_font)

    def _generate_features_benefits(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate features and benefits image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "Powerful Features"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        subtitle_font = self._load_font(24)
        subtitle_text = "Everything you need to manage your data professionally"
        subtitle_bbox = draw.textbbox((0, 0), subtitle_text, font=subtitle_font)
        subtitle_w = subtitle_bbox[2] - subtitle_bbox[0]
        draw.text(((width - subtitle_w) // 2, 130), subtitle_text, fill=colors["text_secondary"], font=subtitle_font)

        # Feature cards
        features = [
            {"icon": "📊", "title": "Automated Calculations", "desc": "Pre-built formulas for totals, averages, percentages, and financial metrics"},
            {"icon": "🎨", "title": "Professional Design", "desc": "Clean, modern themes with consistent formatting and visual hierarchy"},
            {"icon": "✅", "title": "Data Validation", "desc": "Dropdown lists, input restrictions, and error prevention built-in"},
            {"icon": "📈", "title": "Dynamic Charts", "desc": "Auto-updating charts that reflect your data in real-time"},
            {"icon": "🔍", "title": "Conditional Formatting", "desc": "Visual alerts for overdue items, low stock, and budget overruns"},
            {"icon": "🔗", "title": "Cross-Sheet Navigation", "desc": "Hyperlinked tabs and navigation for seamless workflow"},
            {"icon": "🛡️", "title": "Protected Formulas", "desc": "Lock formulas while keeping input cells editable"},
            {"icon": "📱", "title": "Google Sheets Compatible", "desc": "Works seamlessly in both Excel and Google Sheets"},
        ]

        card_w = (width - 120) // 2
        card_h = 160
        start_x = 60
        start_y = 200
        gap_x = 60
        gap_y = 30

        icon_font = self._load_font(40)
        feature_title_font = self._load_font(22, bold=True)
        feature_desc_font = self._load_font(18)

        for i, feature in enumerate(features):
            col = i % 2
            row = i // 2
            x = start_x + col * (card_w + gap_x)
            y = start_y + row * (card_h + gap_y)

            # Card background
            draw.rounded_rectangle(
                [x, y, x + card_w, y + card_h],
                radius=16,
                fill=colors["surface"],
                outline=colors["border"],
                width=2
            )

            # Icon
            draw.text((x + 25, y + 25), feature["icon"], font=icon_font)

            # Title
            draw.text((x + 90, y + 25), feature["title"], fill=colors["text"], font=feature_title_font)

            # Description
            self._draw_wrapped_text(
                draw, feature["desc"],
                x + 90, y + 65,
                card_w - 100, card_h - 80,
                feature_desc_font, colors["text_secondary"]
            )

    def _generate_whats_included(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate what's included image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "What's Included"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        items = workbook_data.get('included_items', [
            "📁 Main Excel Workbook (.xlsx)",
            "📄 PDF User Guide with screenshots",
            "🎬 Video Tutorial (MP4)",
            "🖼️ Etsy Listing Images (8 professional graphics)",
            "📋 Setup Instructions",
            "🔧 Customization Guide",
            "❓ Troubleshooting FAQ",
        ])

        item_font = self._load_font(28)
        check_font = self._load_font(32)

        start_y = 180
        for i, item in enumerate(items):
            y = start_y + i * 80

            # Checkmark
            draw.text((100, y), "✓", fill=colors["success"], font=check_font)

            # Item text
            draw.text((160, y + 2), item, fill=colors["text"], font=item_font)

            # Divider line
            if i < len(items) - 1:
                draw.line([(100, y + 60), (width - 100, y + 60)], fill=colors["border"], width=1)

        # File format badges
        badge_y = height - 120
        formats = ["XLSX", "PDF", "MP4", "PNG"]
        format_font = self._load_font(20, bold=True)

        for i, fmt in enumerate(formats):
            x = 100 + i * 220
            badge_w = 180
            badge_h = 60

            draw.rounded_rectangle(
                [x, badge_y, x + badge_w, badge_y + badge_h],
                radius=10,
                fill=colors["primary"]
            )

            text_bbox = draw.textbbox((0, 0), fmt, font=format_font)
            text_w = text_bbox[2] - text_bbox[0]
            draw.text((x + (badge_w - text_w) // 2, badge_y + 15), fmt, fill="white", font=format_font)

    def _generate_compatibility(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate compatibility image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "Universal Compatibility"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        subtitle_font = self._load_font(24)
        subtitle_text = "Works everywhere you work"
        subtitle_bbox = draw.textbbox((0, 0), subtitle_text, font=subtitle_font)
        subtitle_w = subtitle_bbox[2] - subtitle_bbox[0]
        draw.text(((width - subtitle_w) // 2, 130), subtitle_text, fill=colors["text_secondary"], font=subtitle_font)

        # Platform cards
        platforms = [
            {"name": "Microsoft Excel", "versions": "2016, 2019, 2021, 365", "icon": "🟢", "color": "#217346"},
            {"name": "Google Sheets", "versions": "Web, Mobile", "icon": "🟢", "color": "#4285F4"},
            {"name": "LibreOffice Calc", "versions": "7.0+", "icon": "🟢", "color": "#F57924"},
            {"name": "Apple Numbers", "versions": "10.0+", "icon": "🟡", "color": "#007AFF"},
            {"name": "Excel Online", "versions": "Web", "icon": "🟢", "color": "#217346"},
            {"name": "Mobile Apps", "versions": "iOS & Android", "icon": "🟢", "color": "#4285F4"},
        ]

        card_w = (width - 120) // 3
        card_h = 200
        start_x = 60
        start_y = 200
        gap = 30

        platform_font = self._load_font(24, bold=True)
        version_font = self._load_font(18)
        icon_font = self._load_font(48)

        for i, platform in enumerate(platforms):
            col = i % 3
            row = i // 3
            x = start_x + col * (card_w + gap)
            y = start_y + row * (card_h + gap)

            # Card
            draw.rounded_rectangle(
                [x, y, x + card_w, y + card_h],
                radius=16,
                fill=colors["surface"],
                outline=colors["border"],
                width=2
            )

            # Icon
            draw.text((x + 30, y + 30), platform["icon"], font=icon_font)

            # Name
            draw.text((x + 30, y + 90), platform["name"], fill=colors["text"], font=platform_font)

            # Versions
            draw.text((x + 30, y + 130), platform["versions"], fill=colors["text_secondary"], font=version_font)

            # Status badge
            badge_color = platform["color"]
            draw.rounded_rectangle(
                [x + card_w - 140, y + 20, x + card_w - 20, y + 60],
                radius=20,
                fill=badge_color
            )
            status_text = "Fully Supported" if platform["icon"] == "🟢" else "Partial"
            status_font = self._load_font(14, bold=True)
            draw.text((x + card_w - 130, y + 28), status_text, fill="white", font=status_font)

    def _generate_how_it_works(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate how it works image."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "How It Works"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        steps = [
            {"number": "1", "title": "Download", "desc": "Get your .xlsx file instantly after purchase"},
            {"number": "2", "title": "Open", "desc": "Open in Excel, Google Sheets, or LibreOffice"},
            {"number": "3", "title": "Enable", "desc": "Click 'Enable Content' for formulas to work"},
            {"number": "4", "title": "Enter Data", "desc": "Fill in your information in the input sheets"},
            {"number": "5", "title": "Analyze", "desc": "Watch dashboards and charts update automatically"},
        ]

        step_font = self._load_font(24, bold=True)
        desc_font = self._load_font(20)
        number_font = self._load_font(36, bold=True)

        step_w = 300
        step_h = 140
        gap = 40
        total_w = len(steps) * step_w + (len(steps) - 1) * gap
        start_x = (width - total_w) // 2
        start_y = 200

        for i, step in enumerate(steps):
            x = start_x + i * (step_w + gap)
            y = start_y

            # Step card
            draw.rounded_rectangle(
                [x, y, x + step_w, y + step_h],
                radius=16,
                fill=colors["surface"],
                outline=colors["border"],
                width=2
            )

            # Number circle
            circle_r = 40
            circle_x = x + step_w // 2
            circle_y = y + 50
            draw.ellipse(
                [circle_x - circle_r, circle_y - circle_r, circle_x + circle_r, circle_y + circle_r],
                fill=colors["primary"]
            )
            num_bbox = draw.textbbox((0, 0), step["number"], font=number_font)
            num_w = num_bbox[2] - num_bbox[0]
            draw.text((circle_x - num_w // 2, circle_y - 20), step["number"], fill="white", font=number_font)

            # Title
            title_bbox = draw.textbbox((0, 0), step["title"], font=step_font)
            title_w = title_bbox[2] - title_bbox[0]
            draw.text((x + (step_w - title_w) // 2, y + 110), step["title"], fill=colors["text"], font=step_font)

            # Description (below card)
            desc_y = y + step_h + 15
            self._draw_wrapped_text(
                draw, step["desc"],
                x + 20, desc_y,
                step_w - 40, 60,
                desc_font, colors["text_secondary"]
            )

            # Arrow to next step
            if i < len(steps) - 1:
                arrow_x = x + step_w + 10
                arrow_y = y + step_w // 2
                draw.polygon([
                    (arrow_x, arrow_y - 15),
                    (arrow_x + 30, arrow_y),
                    (arrow_x, arrow_y + 15)
                ], fill=colors["accent"])

    def _generate_product_mockup(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str], workbook_data: Dict[str, Any]):
        """Generate product mockup image (laptop/tablet frame)."""
        width, height = img.size

        # Title
        title_font = self._load_font(48, bold=True)
        title_text = "See It In Action"
        title_bbox = draw.textbbox((0, 0), title_text, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, 60), title_text, fill=colors["text"], font=title_font)

        # Laptop mockup
        laptop_w = int(width * 0.8)
        laptop_h = int(laptop_w * 0.6)
        laptop_x = (width - laptop_w) // 2
        laptop_y = 160

        # Laptop body
        body_radius = 8
        draw.rounded_rectangle(
            [laptop_x, laptop_y, laptop_x + laptop_w, laptop_y + laptop_h],
            radius=body_radius,
            fill=colors["text"]
        )

        # Screen
        screen_margin = 12
        screen_x = laptop_x + screen_margin
        screen_y = laptop_y + screen_margin
        screen_w = laptop_w - 2 * screen_margin
        screen_h = laptop_h - 2 * screen_margin - 20

        draw.rounded_rectangle(
            [screen_x, screen_y, screen_x + screen_w, screen_y + screen_h],
            radius=4,
            fill=colors["background"]
        )

        # Draw worksheet content on screen
        self._draw_mock_worksheet_on_screen(draw, screen_x, screen_y, screen_w, screen_h, colors)

        # Laptop base
        base_h = 20
        base_y = laptop_y + laptop_h
        draw.rounded_rectangle(
            [laptop_x + 30, base_y, laptop_x + laptop_w - 30, base_y + base_h],
            radius=4,
            fill=colors["text"]
        )

        # Keyboard area
        kb_y = base_y + 8
        for i in range(10):
            key_x = laptop_x + 50 + i * (laptop_w - 100) // 10
            draw.rounded_rectangle(
                [key_x, kb_y, key_x + (laptop_w - 100) // 10 - 4, kb_y + 8],
                radius=2,
                fill=adjust_color_brightness(colors["text"], 0.7)
            )

    def _draw_mock_worksheet_on_screen(self, draw: ImageDraw.Draw, x: int, y: int, w: int, h: int, colors: Dict[str, str]):
        """Draw a mock worksheet inside the laptop screen."""
        # Header bar
        draw.rectangle([x, y, x + w, y + 40], fill=colors["primary"])

        # Tab bar
        tab_y = y + 40
        tabs = ["Dashboard", "Data", "Reports"]
        tab_w = w // len(tabs)
        tab_font = self._load_font(12, bold=True)

        for i, tab in enumerate(tabs):
            tx = x + i * tab_w
            tab_color = colors["primary"] if i == 0 else adjust_color_brightness(colors["primary"], 0.7)
            draw.rectangle([tx, tab_y, tx + tab_w, tab_y + 30], fill=tab_color)
            tb = draw.textbbox((0, 0), tab, font=tab_font)
            tw = tb[2] - tb[0]
            draw.text((tx + (tab_w - tw) // 2, tab_y + 6), tab, fill="white", font=tab_font)

        # Grid
        grid_y = tab_y + 30
        grid_h = h - 70
        rows = 8
        cols = 6
        cell_w = w // cols
        cell_h = grid_h // rows

        header_font = self._load_font(10, bold=True)
        cell_font = self._load_font(9)

        headers = ["Date", "Category", "Item", "Qty", "Price", "Total"]
        for col_idx, header in enumerate(headers):
            cx = x + col_idx * cell_w
            draw.rectangle([cx, grid_y, cx + cell_w, grid_y + cell_h], fill=colors["primary"])
            tb = draw.textbbox((0, 0), header, font=header_font)
            tw = tb[2] - tb[0]
            draw.text((cx + (cell_w - tw) // 2, grid_y + 3), header, fill="white", font=header_font)

        # Data
        for row_idx in range(1, rows):
            ry = grid_y + row_idx * cell_h
            bg = colors["background"] if row_idx % 2 == 0 else "white"
            for col_idx in range(cols):
                cx = x + col_idx * cell_w
                draw.rectangle([cx, ry, cx + cell_w, ry + cell_h], fill=bg, outline=colors["border"])
                if row_idx <= 5 and col_idx < len(headers):
                    sample_vals = [
                        "Jan 15", "Sales", "Product A", "10", "$29.99", "$299.90"
                    ]
                    if col_idx < len(sample_vals):
                        draw.text((cx + 4, ry + 2), sample_vals[col_idx], fill=colors["text"], font=cell_font)

    def _add_branding(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str]):
        """Add brand watermark/logo."""
        width, height = img.size
        brand_font = self._load_font(18, bold=True)
        brand_text = config.brand_name

        # Bottom right
        bbox = draw.textbbox((0, 0), brand_text, font=brand_font)
        bw = bbox[2] - bbox[0]
        draw.text((width - bw - 30, height - 40), brand_text, fill=colors["text_secondary"], font=brand_font)

    def _add_watermark(self, draw: ImageDraw.Draw, img: Image.Image, config: ImageConfig, colors: Dict[str, str]):
        """Add diagonal watermark."""
        width, height = img.size
        watermark_font = self._load_font(100, bold=True)
        watermark_text = "SAMPLE"

        # Create watermark layer
        watermark = Image.new('RGBA', (width, height), (0, 0, 0, 0))
        w_draw = ImageDraw.Draw(watermark)

        # Diagonal text
        for angle in [-30, 30]:
            for y in range(-height, height * 2, 300):
                for x in range(-width, width * 2, 500):
                    w_draw.text((x, y), watermark_text, fill=(128, 128, 128, 30), font=watermark_font)

        # Rotate and composite
        watermark = watermark.rotate(15, expand=False)
        img.paste(watermark, (0, 0), watermark)

    def _draw_wrapped_text(self, draw: ImageDraw.Draw, text: str, x: int, y: int, max_w: int, max_h: int, font: ImageFont.FreeTypeFont, color: str):
        """Draw text wrapped to fit in a box."""
        words = text.split()
        lines = []
        current_line = []

        for word in words:
            test_line = ' '.join(current_line + [word])
            bbox = draw.textbbox((0, 0), test_line, font=font)
            w = bbox[2] - bbox[0]
            if w <= max_w:
                current_line.append(word)
            else:
                lines.append(' '.join(current_line))
                current_line = [word]

        if current_line:
            lines.append(' '.join(current_line))

        line_h = font.size + 4
        for i, line in enumerate(lines):
            if y + i * line_h > y + max_h:
                break
            draw.text((x, y + i * line_h), line, fill=color, font=font)

    def _extract_features(self, workbook_data: Dict[str, Any]) -> List[str]:
        """Extract feature list from workbook data."""
        if workbook_data and 'features' in workbook_data:
            return workbook_data['features']

        # Default features based on workbook content
        features = []
        sheets = workbook_data.get('worksheets', [])

        for sheet in sheets:
            if 'chart' in str(sheet).lower() or 'dashboard' in sheet.get('name', '').lower():
                features.append("Dynamic Charts & Dashboards")
                break

        for sheet in sheets:
            cols = sheet.get('columns', [])
            for col in cols:
                if col.get('validation'):
                    features.append("Data Validation & Dropdowns")
                    break
            if "Data Validation & Dropdowns" in features:
                break

        for sheet in sheets:
            cols = sheet.get('columns', [])
            for col in cols:
                if col.get('formula'):
                    features.append("Automated Formulas")
                    break
            if "Automated Formulas" in features:
                break

        for sheet in sheets:
            cols = sheet.get('columns', [])
            for col in cols:
                if col.get('conditional_formatting'):
                    features.append("Conditional Formatting Alerts")
                    break
            if "Conditional Formatting Alerts" in features:
                break

        if not features:
            features = [
                "Professional Design",
                "Automated Calculations",
                "Easy Data Entry",
                "Print Ready"
            ]

        return features[:4]

    def save_image(self, base64_str: str, filepath: Path) -> bool:
        """Save base64 image to file."""
        try:
            img = base64_to_image(base64_str)
            img.save(filepath, format='PNG')
            return True
        except Exception as e:
            print(f"Failed to save image: {e}")
            return False


def base64_to_image(base64_str: str) -> Image.Image:
    """Convert base64 string to PIL Image."""
    import base64
    import io
    image_data = base64.b64decode(base64_str)
    return Image.open(io.BytesIO(image_data))


def create_image_engine(config=None) -> ImageEngine:
    """Factory function to create an image engine."""
    return ImageEngine(config)