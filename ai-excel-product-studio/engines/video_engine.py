"""
Video Engine for AI Excel Product Studio.
Generates instructional videos for workbook products.
"""

import io
import os
import json
import logging
import tempfile
import subprocess
from typing import Dict, List, Any, Optional, Tuple
from pathlib import Path
from dataclasses import dataclass, asdict
from datetime import datetime

from PIL import Image, ImageDraw, ImageFont, ImageColor

try:
    from moviepy.editor import (
        VideoFileClip, ImageClip, TextClip, CompositeVideoClip,
        concatenate_videoclips, AudioFileClip, ColorClip
    )
    from moviepy.video.fx import resize, fadein, fadeout
    HAS_MOVIEPY = True
except ImportError:
    HAS_MOVIEPY = False
    VideoFileClip = ImageClip = TextClip = CompositeVideoClip = None
    concatenate_videoclips = AudioFileClip = ColorClip = None

from config import get_config, get_theme
from utils.helpers import image_to_base64, base64_to_image, get_timestamp_str


logger = logging.getLogger(__name__)


@dataclass
class VideoScene:
    """Represents a single scene in the tutorial video."""
    section: str
    duration: int  # seconds
    narration: str
    visual_type: str  # screenshot, text_slide, worksheet_demo, chart_demo
    visual_data: Dict[str, Any]
    highlights: List[str] = None
    key_points: List[str] = None

    def __post_init__(self):
        if self.highlights is None:
            self.highlights = []
        if self.key_points is None:
            self.key_points = []


@dataclass
class VideoConfig:
    """Configuration for video generation."""
    width: int = 1920
    height: int = 1080
    fps: int = 30
    duration: int = 120  # total target duration
    aspect_ratio: str = "16:9"
    voice_enabled: bool = False
    subtitles_enabled: bool = True
    background_music: bool = False
    style: str = "professional"
    theme_name: str = "Modern Professional"
    brand_name: str = "AI Excel Product Studio"


class VideoEngine:
    """Engine for generating instructional videos."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.video_config = VideoConfig()
        self.temp_dir = Path("temp/video")
        self.temp_dir.mkdir(parents=True, exist_ok=True)

        # Check for FFmpeg
        self.has_ffmpeg = self._check_ffmpeg()

    def _check_ffmpeg(self) -> bool:
        """Check if FFmpeg is available."""
        try:
            subprocess.run(['ffmpeg', '-version'], capture_output=True, check=True)
            return True
        except (subprocess.SubprocessError, FileNotFoundError):
            return False

    def is_available(self) -> bool:
        """Check if video generation is available."""
        return HAS_MOVIEPY and self.has_ffmpeg

    def generate_tutorial_video(
        self,
        workbook_spec: Dict[str, Any],
        video_config: VideoConfig = None,
        workbook_previews: Dict[str, str] = None
    ) -> Dict[str, Any]:
        """
        Generate a tutorial video for the workbook.
        Returns dict with video_base64, script, scenes, and status.
        """
        if video_config:
            self.video_config = video_config

        if not self.is_available():
            # Return script and scene plan instead
            return self._generate_script_only(workbook_spec)

        try:
            # Generate scenes from spec
            scenes = self._create_scenes_from_spec(workbook_spec)

            # Generate visual assets for each scene
            scene_assets = self._generate_scene_assets(scenes, workbook_spec, workbook_previews)

            # Create video clips
            clips = self._create_video_clips(scenes, scene_assets)

            # Concatenate and render
            final_video = self._render_video(clips)

            # Save video
            video_path = self.temp_dir / f"tutorial_{get_timestamp_str()}.mp4"
            final_video.write_videofile(
                str(video_path),
                fps=self.video_config.fps,
                codec='libx264',
                audio_codec='aac',
                threads=4,
                logger=None
            )

            # Read and encode
            with open(video_path, 'rb') as f:
                video_bytes = f.read()

            video_base64 = image_to_base64(Image.open(io.BytesIO(video_bytes))) if False else self._encode_video_base64(video_bytes)

            return {
                "success": True,
                "video_base64": video_base64,
                "video_path": str(video_path),
                "duration": sum(s.duration for s in scenes),
                "scenes": [asdict(s) for s in scenes],
                "script": self._generate_script_text(scenes)
            }

        except Exception as e:
            logger.exception("Video generation failed")
            return {
                "success": False,
                "error": str(e),
                "script": self._generate_script_only(workbook_spec).get("script", "")
            }

    def _generate_script_only(self, workbook_spec: Dict[str, Any]) -> Dict[str, Any]:
        """Generate tutorial script and scene plan without video rendering."""
        scenes = self._create_scenes_from_spec(workbook_spec)

        return {
            "success": True,
            "video_base64": None,
            "video_path": None,
            "duration": sum(s.duration for s in scenes),
            "scenes": [asdict(s) for s in scenes],
            "script": self._generate_script_text(scenes),
            "fallback": True,
            "message": "Video generation not available. Script and scene plan provided."
        }

    def _create_scenes_from_spec(self, spec: Dict[str, Any]) -> List[VideoScene]:
        """Create video scenes from workbook specification."""
        scenes = []
        worksheets = spec.get("worksheets", [])
        total_duration = self.video_config.duration

        # Time allocation
        intro_time = int(total_duration * 0.10)  # 10%
        overview_time = int(total_duration * 0.15)  # 15%
        worksheet_time = int(total_duration * 0.50)  # 50%
        demo_time = int(total_duration * 0.15)  # 15%
        tips_time = int(total_duration * 0.05)  # 5%
        outro_time = total_duration - intro_time - overview_time - worksheet_time - demo_time - tips_time

        # 1. Introduction
        scenes.append(VideoScene(
            section="Introduction",
            duration=intro_time,
            narration=(
                f"Welcome to {spec.get('title', 'this Excel workbook')} tutorial. "
                f"{spec.get('description', 'This professional workbook helps you manage your data efficiently.')}. "
                f"In this video, we'll walk through every worksheet and feature."
            ),
            visual_type="text_slide",
            visual_data={"title": spec.get('title', 'Workbook Tutorial'), "subtitle": spec.get('description', '')},
            key_points=["Workbook overview", "Key features", "What you'll learn"]
        ))

        # 2. Workbook Overview
        scenes.append(VideoScene(
            section="Workbook Overview",
            duration=overview_time,
            narration=(
                f"This workbook contains {len(worksheets)} worksheets: "
                f"{', '.join([ws.get('name', 'Sheet') for ws in worksheets])}. "
                f"Each sheet serves a specific purpose in your workflow."
            ),
            visual_type="screenshot",
            visual_data={"type": "workbook_structure", "worksheets": worksheets},
            key_points=[ws.get('name', '') for ws in worksheets]
        ))

        # 3. Worksheet-by-worksheet walkthrough
        time_per_sheet = worksheet_time // max(1, len(worksheets)) if worksheets else 0

        for ws in worksheets:
            ws_name = ws.get('name', 'Worksheet')
            ws_purpose = ws.get('purpose', '')
            columns = ws.get('columns', [])
            charts = ws.get('charts', [])
            kpis = ws.get('kpis', [])

            narration = f"Let's look at the {ws_name} sheet. {ws_purpose}. "
            narration += f"It has {len(columns)} columns including "

            key_cols = [c.get('name', '') for c in columns[:5]]
            narration += ", ".join(key_cols)
            if len(columns) > 5:
                narration += f" and {len(columns) - 5} more"

            if charts:
                narration += f". It includes {len(charts)} chart(s) for visualization"
            if kpis:
                narration += f" and {len(kpis)} KPI indicator(s)"

            scenes.append(VideoScene(
                section=f"Worksheet: {ws_name}",
                duration=time_per_sheet,
                narration=narration,
                visual_type="worksheet_demo",
                visual_data={
                    "worksheet": ws,
                    "columns": columns,
                    "charts": charts,
                    "kpis": kpis
                },
                highlights=[c.get('name', '') for c in columns if c.get('formula')][:3],
                key_points=[c.get('name', '') for c in columns[:5]]
            ))

        # 4. Data Entry Demonstration
        if worksheets:
            input_sheet = next((ws for ws in worksheets if 'input' in ws.get('name', '').lower() or 'data' in ws.get('name', '').lower() or 'entry' in ws.get('name', '').lower()), worksheets[0])
            input_cols = input_sheet.get('columns', [])
            dropdown_cols = [c for c in input_cols if c.get('validation', {}).get('type') == 'list']

            scenes.append(VideoScene(
                section="Data Entry Walkthrough",
                duration=demo_time,
                narration=(
                    f"Now let's see how to enter data. Start with the {input_sheet.get('name', 'input')} sheet. "
                    f"Enter your data row by row. "
                    f"{'Some columns have dropdown menus for consistent data entry. ' if dropdown_cols else ''}"
                    f"Formulas will calculate automatically as you type."
                ),
                visual_type="worksheet_demo",
                visual_data={
                    "worksheet": input_sheet,
                    "demo_type": "data_entry",
                    "dropdown_columns": [c.get('name', '') for c in dropdown_cols]
                },
                highlights=[c.get('name', '') for c in dropdown_cols],
                key_points=["Enter data in input columns", "Dropdowns for consistency", "Formulas auto-calculate"]
            ))

        # 5. Dashboard & Formula Explanation
        dashboard_sheet = next((ws for ws in worksheets if 'dash' in ws.get('name', '').lower() or 'summary' in ws.get('name', '').lower()), None)
        if dashboard_sheet:
            scenes.append(VideoScene(
                section="Dashboard & Formulas",
                duration=demo_time,
                narration=(
                    f"The {dashboard_sheet.get('name', 'Dashboard')} sheet shows your key metrics at a glance. "
                    f"All charts and KPIs update automatically when you enter data. "
                    f"Key formulas include SUMIF for category totals, VLOOKUP for lookups, and conditional formatting for alerts."
                ),
                visual_type="chart_demo",
                visual_data={
                    "worksheet": dashboard_sheet,
                    "charts": dashboard_sheet.get('charts', []),
                    "kpis": dashboard_sheet.get('kpis', [])
                },
                key_points=["Auto-updating charts", "KPI cards", "Cross-sheet formulas"]
            ))

        # 6. Tips & Troubleshooting
        scenes.append(VideoScene(
            section="Tips & Troubleshooting",
            duration=tips_time,
            narration=(
                "A few tips: Always enable content when opening to activate formulas. "
                "Don't delete or move the header row. "
                "If formulas show errors, check that your data matches the expected format. "
                "Use the dropdown lists for consistent data entry. "
                "The workbook is protected to prevent accidental formula changes - you can unprotect sheets if needed."
            ),
            visual_type="text_slide",
            visual_data={
                "title": "Tips & Troubleshooting",
                "bullets": [
                    "Enable content on opening",
                    "Don't delete header rows",
                    "Use dropdown lists",
                    "Sheets are protected (review tab to unprotect)",
                    "Check data formats if errors appear"
                ]
            },
            key_points=["Enable content", "Data formats", "Sheet protection"]
        ))

        # 7. Conclusion
        scenes.append(VideoScene(
            section="Conclusion",
            duration=outro_time,
            narration=(
                f"That's it! You're ready to use {spec.get('title', 'this workbook')}. "
                f"Refer to the included PDF guide for detailed instructions. "
                f"Thank you for choosing this professional Excel solution."
            ),
            visual_type="text_slide",
            visual_data={
                "title": "Ready to Go!",
                "subtitle": "See the PDF guide for complete documentation"
            },
            key_points=["PDF guide included", "Video tutorial complete", "Support available"]
        ))

        return scenes

    def _generate_scene_assets(
        self,
        scenes: List[VideoScene],
        workbook_spec: Dict[str, Any],
        workbook_previews: Dict[str, str] = None
    ) -> Dict[str, Any]:
        """Generate visual assets for each scene."""
        assets = {}

        for i, scene in enumerate(scenes):
            if scene.visual_type == "text_slide":
                assets[f"scene_{i}"] = self._create_text_slide(scene.visual_data)

            elif scene.visual_type == "screenshot":
                assets[f"scene_{i}"] = self._create_structure_slide(scene.visual_data)

            elif scene.visual_type == "worksheet_demo":
                assets[f"scene_{i}"] = self._create_worksheet_demo_slide(scene.visual_data, workbook_previews)

            elif scene.visual_type == "chart_demo":
                assets[f"scene_{i}"] = self._create_chart_demo_slide(scene.visual_data)

        return assets

    def _create_text_slide(self, data: Dict[str, Any]) -> Image.Image:
        """Create a text slide image."""
        width, height = self.video_config.width, self.video_config.height
        img = Image.new('RGB', (width, height), color='#f8fafc')
        draw = ImageDraw.Draw(img)

        theme = get_theme(self.video_config.theme_name)
        colors = {
            "primary": theme.get("primary", "#1e3a5f"),
            "text": theme.get("text", "#1e293b"),
            "text_secondary": theme.get("text_secondary", "#64748b"),
            "accent": theme.get("accent", "#00a86b"),
        }

        # Title
        try:
            title_font = ImageFont.truetype("arialbd.ttf", 60)
            subtitle_font = ImageFont.truetype("arial.ttf", 32)
            bullet_font = ImageFont.truetype("arial.ttf", 28)
        except Exception:
            title_font = ImageFont.load_default()
            subtitle_font = ImageFont.load_default()
            bullet_font = ImageFont.load_default()

        title = data.get("title", "")
        subtitle = data.get("subtitle", "")
        bullets = data.get("bullets", [])

        # Draw title
        title_bbox = draw.textbbox((0, 0), title, font=title_font)
        title_w = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_w) // 2, height // 3 - 60), title, fill=colors["primary"], font=title_font)

        # Draw subtitle
        if subtitle:
            sub_bbox = draw.textbbox((0, 0), subtitle, font=subtitle_font)
            sub_w = sub_bbox[2] - sub_bbox[0]
            draw.text(((width - sub_w) // 2, height // 3 + 20), subtitle, fill=colors["text_secondary"], font=subtitle_font)

        # Draw bullets
        bullet_y = height // 2 + 20
        for bullet in bullets:
            bullet_text = f"• {bullet}"
            draw.text((width // 4, bullet_y), bullet_text, fill=colors["text"], font=bullet_font)
            bullet_y += 50

        # Brand
        brand_font = ImageFont.truetype("arialbd.ttf", 24)
        brand_text = self.video_config.brand_name
        draw.text((width - 300, height - 60), brand_text, fill=colors["text_secondary"], font=brand_font)

        return img

    def _create_structure_slide(self, data: Dict[str, Any]) -> Image.Image:
        """Create a workbook structure overview slide."""
        width, height = self.video_config.width, self.video_config.height
        img = Image.new('RGB', (width, height), color='#f8fafc')
        draw = ImageDraw.Draw(img)

        theme = get_theme(self.video_config.theme_name)
        colors = {
            "primary": theme.get("primary", "#1e3a5f"),
            "text": theme.get("text", "#1e293b"),
            "text_secondary": theme.get("text_secondary", "#64748b"),
            "surface": theme.get("surface", "#ffffff"),
            "border": theme.get("border", "#e2e8f0"),
        }

        worksheets = data.get("worksheets", [])

        try:
            title_font = ImageFont.truetype("arialbd.ttf", 50)
            sheet_font = ImageFont.truetype("arialbd.ttf", 32)
            desc_font = ImageFont.truetype("arial.ttf", 24)
        except Exception:
            title_font = sheet_font = desc_font = ImageFont.load_default()

        # Title
        draw.text((width // 2 - 200, 80), "Workbook Structure", fill=colors["primary"], font=title_font)

        # Worksheet cards
        card_w = (width - 160) // 2
        card_h = 180
        start_x = 80
        start_y = 180
        gap = 40

        for i, ws in enumerate(worksheets):
            col = i % 2
            row = i // 2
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

            # Sheet name
            name = ws.get('name', 'Sheet')
            draw.text((x + 30, y + 30), name, fill=colors["primary"], font=sheet_font)

            # Purpose
            purpose = ws.get('purpose', '')
            if purpose:
                draw.text((x + 30, y + 80), purpose[:80], fill=colors["text"], font=desc_font)

            # Column count
            cols = len(ws.get('columns', []))
            draw.text((x + 30, y + 130), f"{cols} columns", fill=colors["text_secondary"], font=desc_font)

        return img

    def _create_worksheet_demo_slide(self, data: Dict[str, Any], previews: Dict[str, str] = None) -> Image.Image:
        """Create a worksheet demonstration slide."""
        width, height = self.video_config.width, self.video_config.height
        img = Image.new('RGB', (width, height), color='#f8fafc')
        draw = ImageDraw.Draw(img)

        theme = get_theme(self.video_config.theme_name)
        colors = {
            "primary": theme.get("primary", "#1e3a5f"),
            "text": theme.get("text", "#1e293b"),
            "text_secondary": theme.get("text_secondary", "#64748b"),
            "surface": theme.get("surface", "#ffffff"),
            "border": theme.get("border", "#e2e8f0"),
            "accent": theme.get("accent", "#00a86b"),
            "success": theme.get("success", "#059669"),
        }

        worksheet = data.get("worksheet", {})
        columns = data.get("columns", [])
        demo_type = data.get("demo_type", "overview")
        dropdown_cols = data.get("dropdown_columns", [])

        try:
            title_font = ImageFont.truetype("arialbd.ttf", 40)
            header_font = ImageFont.truetype("arialbd.ttf", 18)
            cell_font = ImageFont.truetype("arial.ttf", 16)
            label_font = ImageFont.truetype("arialbd.ttf", 16)
        except Exception:
            title_font = header_font = cell_font = label_font = ImageFont.load_default()

        # Title
        ws_name = worksheet.get('name', 'Worksheet')
        draw.text((80, 50), f"{ws_name} - {demo_type.title()}", fill=colors["primary"], font=title_font)

        # Draw worksheet grid
        grid_x = 80
        grid_y = 130
        cols = min(len(columns), 8)
        rows = 8
        cell_w = (width - 160) // cols
        cell_h = 45

        # Headers
        for col_idx, col in enumerate(columns[:cols]):
            x = grid_x + col_idx * cell_w
            y = grid_y

            # Highlight formula columns
            is_formula = col.get('formula') is not None
            is_dropdown = col.get('name', '') in dropdown_cols

            if is_formula:
                header_bg = colors["accent"]
            elif is_dropdown:
                header_bg = colors["warning"]
            else:
                header_bg = colors["primary"]

            draw.rectangle([x, y, x + cell_w, y + cell_h], fill=header_bg)
            draw.text((x + 8, y + 10), col.get('name', '')[:18], fill="white", font=header_font)

            # Formula indicator
            if is_formula:
                draw.text((x + cell_w - 60, y + 10), "fx", fill="white", font=label_font)
            elif is_dropdown:
                draw.text((x + cell_w - 60, y + 10), "▼", fill="white", font=label_font)

        # Sample data rows
        for row_idx in range(1, rows):
            y = grid_y + row_idx * cell_h
            bg = '#ffffff' if row_idx % 2 == 0 else '#f8fafc'

            for col_idx in range(cols):
                x = grid_x + col_idx * cell_w
                draw.rectangle([x, y, x + cell_w, y + cell_h], fill=bg, outline=colors["border"])

                # Sample data
                if col_idx < len(columns):
                    col = columns[col_idx]
                    dt = col.get('data_type', 'text')

                    if dt == 'currency':
                        val = f"${(row_idx * 100 + col_idx * 50):,.2f}"
                    elif dt == 'number':
                        val = f"{row_idx * 10 + col_idx}"
                    elif dt == 'percentage':
                        val = f"{(row_idx * 10) % 100}%"
                    elif dt == 'date':
                        val = f"2024-{row_idx:02d}-{col_idx+1:02d}"
                    elif dt == 'dropdown':
                        opts = col.get('validation', {}).get('options', ['Option 1'])
                        val = opts[row_idx % len(opts)]
                    elif col.get('formula'):
                        val = f"={col['formula'][:15]}..."
                    else:
                        val = f"{col.get('name', 'Data')} {row_idx}"

                    text_color = colors["accent"] if col.get('formula') else colors["text"]
                    draw.text((x + 8, y + 8), val[:20], fill=text_color, font=cell_font)

        # Legend
        legend_y = grid_y + rows * cell_h + 30
        draw.text((grid_x, legend_y), "Legend:", fill=colors["text_secondary"], font=label_font)
        draw.text((grid_x + 80, legend_y), "■ Formula column", fill=colors["accent"], font=cell_font)
        draw.text((grid_x + 280, legend_y), "■ Dropdown column", fill=colors["warning"], font=cell_font)
        draw.text((grid_x + 480, legend_y), "■ Auto-calculates", fill=colors["success"], font=cell_font)

        return img

    def _create_chart_demo_slide(self, data: Dict[str, Any]) -> Image.Image:
        """Create a chart/dashboard demonstration slide."""
        width, height = self.video_config.width, self.video_config.height
        img = Image.new('RGB', (width, height), color='#f8fafc')
        draw = ImageDraw.Draw(img)

        theme = get_theme(self.video_config.theme_name)
        colors = {
            "primary": theme.get("primary", "#1e3a5f"),
            "text": theme.get("text", "#1e293b"),
            "text_secondary": theme.get("text_secondary", "#64748b"),
            "surface": theme.get("surface", "#ffffff"),
            "border": theme.get("border", "#e2e8f0"),
            "accent": theme.get("accent", "#00a86b"),
            "success": theme.get("success", "#059669"),
            "warning": theme.get("warning", "#d97706"),
        }

        charts = data.get("charts", [])
        kpis = data.get("kpis", [])

        try:
            title_font = ImageFont.truetype("arialbd.ttf", 40)
            kpi_label_font = ImageFont.truetype("arial.ttf", 20)
            kpi_value_font = ImageFont.truetype("arialbd.ttf", 36)
            chart_font = ImageFont.truetype("arialbd.ttf", 24)
        except Exception:
            title_font = kpi_label_font = kpi_value_font = chart_font = ImageFont.load_default()

        # Title
        draw.text((80, 50), "Dashboard & Charts", fill=colors["primary"], font=title_font)

        # KPI Cards
        kpi_data = [
            {"label": "Total Revenue", "value": "$127,450", "trend": "+12%"},
            {"label": "Active Items", "value": "2,847", "trend": "+8%"},
            {"label": "Conversion", "value": "3.24%", "trend": "+0.3%"},
            {"label": "Avg Value", "value": "$87.50", "trend": "-2%"},
        ]

        card_w = (width - 200) // 4
        card_h = 140
        start_x = 80
        start_y = 130

        for i, kpi in enumerate(kpi_data[:4]):
            x = start_x + i * (card_w + 20)
            y = start_y

            draw.rounded_rectangle(
                [x, y, x + card_w, y + card_h],
                radius=12,
                fill=colors["surface"],
                outline=colors["border"],
                width=1
            )

            draw.text((x + 20, y + 15), kpi["label"], fill=colors["text_secondary"], font=kpi_label_font)
            draw.text((x + 20, y + 50), kpi["value"], fill=colors["text"], font=kpi_value_font)
            trend_color = colors["success"] if kpi["trend"].startswith("+") else colors["error"] if "error" in colors else colors["warning"]
            draw.text((x + 20, y + 100), kpi["trend"], fill=trend_color, font=kpi_label_font)

        # Chart area
        chart_y = start_y + card_h + 40
        chart_h = height - chart_y - 80

        draw.rounded_rectangle(
            [start_x, chart_y, width - 80, chart_y + chart_h],
            radius=12,
            fill=colors["surface"],
            outline=colors["border"],
            width=1
        )

        draw.text((start_x + 30, chart_y + 20), "Auto-Updating Charts", fill=colors["text"], font=chart_font)

        # Mock bar chart
        bar_data = [65, 78, 82, 75, 90, 88, 95, 92, 87, 94, 98, 100]
        chart_inner_x = start_x + 40
        chart_inner_y = chart_y + 60
        chart_inner_w = width - 160 - 80
        chart_inner_h = chart_h - 100

        bar_w = chart_inner_w // len(bar_data)
        max_bar_h = chart_inner_h - 40
        base_y = chart_inner_y + chart_inner_h - 40

        months = ["J", "F", "M", "A", "M", "J", "J", "A", "S", "O", "N", "D"]

        for i, val in enumerate(bar_data):
            x = chart_inner_x + i * bar_w + bar_w // 4
            bar_h = int((val / 100) * max_bar_h)
            y = base_y - bar_h

            color = colors["accent"] if val >= 90 else colors["primary"]
            draw.rounded_rectangle(
                [x, y, x + bar_w // 2, base_y],
                radius=4,
                fill=color
            )

            # Month label
            try:
                small_font = ImageFont.truetype("arial.ttf", 14)
            except Exception:
                small_font = ImageFont.load_default()
            draw.text((x + bar_w // 8, base_y + 8), months[i], fill=colors["text_secondary"], font=small_font)

        # Chart types available
        chart_types_y = base_y + 30
        draw.text((chart_inner_x, chart_types_y), "Available: Column, Line, Pie, Doughnut, Area, Scatter", fill=colors["text_secondary"], font=kpi_label_font)

        return img

    def _create_video_clips(self, scenes: List[VideoScene], assets: Dict[str, Any]) -> List:
        """Create MoviePy video clips from scenes and assets."""
        if not HAS_MOVIEPY:
            return []

        clips = []

        for i, scene in enumerate(scenes):
            asset_key = f"scene_{i}"
            if asset_key in assets:
                img = assets[asset_key]
            else:
                img = self._create_text_slide({"title": scene.section, "subtitle": ""})

            # Convert PIL image to MoviePy ImageClip
            img_path = self.temp_dir / f"scene_{i}.png"
            img.save(img_path)

            clip = ImageClip(str(img_path), duration=scene.duration)

            # Add narration as text overlay if subtitles enabled
            if self.video_config.subtitles_enabled and scene.narration:
                # Split narration into chunks for display
                text_clip = TextClip(
                    scene.narration[:200],
                    fontsize=30,
                    color='white',
                    bg_color='rgba(0,0,0,0.7)',
                    size=(self.video_config.width - 100, None),
                    method='caption'
                ).set_position(('center', 'bottom')).set_duration(scene.duration)

                clip = CompositeVideoClip([clip, text_clip])

            # Add fade in/out
            clip = clip.fadein(0.5).fadeout(0.5)

            clips.append(clip)

        return clips

    def _render_video(self, clips: List) -> CompositeVideoClip:
        """Render final video from clips."""
        if not clips:
            # Create a minimal video
            blank = ColorClip(size=(self.video_config.width, self.video_config.height), color=(248, 250, 252), duration=5)
            return blank

        final = concatenate_videoclips(clips, method="compose")
        return final

    def _encode_video_base64(self, video_bytes: bytes) -> str:
        """Encode video bytes to base64."""
        import base64
        return base64.b64encode(video_bytes).decode()

    def _generate_script_text(self, scenes: List[VideoScene]) -> str:
        """Generate full script text from scenes."""
        lines = [
            f"# Tutorial Script: {self.video_config.brand_name}",
            f"# Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            f"# Total Duration: {sum(s.duration for s in scenes)} seconds",
            "",
        ]

        for i, scene in enumerate(scenes):
            lines.append(f"## Scene {i+1}: {scene.section} ({scene.duration}s)")
            lines.append(f"**Visual:** {scene.visual_type}")
            lines.append(f"**Narration:** {scene.narration}")
            if scene.key_points:
                lines.append(f"**Key Points:** {', '.join(scene.key_points)}")
            if scene.highlights:
                lines.append(f"**Highlights:** {', '.join(scene.highlights)}")
            lines.append("")

        return "\n".join(lines)

    def save_script(self, script: str, filepath: Path) -> bool:
        """Save script to file."""
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write(script)
            return True
        except Exception as e:
            logger.error(f"Failed to save script: {e}")
            return False

    def generate_scene_plan_pdf(self, scenes: List[VideoScene], filepath: Path) -> bool:
        """Generate a scene plan PDF (placeholder - would use reportlab)."""
        # This would create a detailed PDF with storyboard
        # For now, save as JSON
        try:
            data = {
                "config": asdict(self.video_config),
                "scenes": [asdict(s) for s in scenes],
                "total_duration": sum(s.duration for s in scenes)
            }
            with open(filepath.with_suffix('.json'), 'w') as f:
                json.dump(data, f, indent=2)
            return True
        except Exception as e:
            logger.error(f"Failed to save scene plan: {e}")
            return False


def create_video_engine(config=None) -> VideoEngine:
    """Factory function to create a video engine."""
    return VideoEngine(config)