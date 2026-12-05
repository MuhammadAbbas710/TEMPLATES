"""
Configuration module for AI Excel Product Studio.
Handles environment variables, model settings, and application configuration.
"""

import os
from typing import Optional
from dataclasses import dataclass
from pathlib import Path

try:
    import streamlit as st
    HAS_STREAMLIT = True
except ImportError:
    HAS_STREAMLIT = False


@dataclass
class AppConfig:
    """Application configuration settings."""

    # API Configuration
    gemini_api_key: Optional[str] = None
    gemini_model: str = "gemini-2.0-flash-exp"
    gemini_timeout: int = 60
    gemini_max_retries: int = 3

    # Application Settings
    app_name: str = "AI Excel Product Studio"
    app_version: str = "1.0.0"
    max_upload_size_mb: int = 50
    max_workbook_sheets: int = 20

    # File Paths
    workspace_dir: str = "workspace"
    assets_dir: str = "assets"
    temp_dir: str = "temp"

    # Image Settings
    default_thumbnail_size: tuple = (2000, 1500)
    supported_image_formats: tuple = ("PNG", "JPG", "JPEG", "WEBP")
    max_images_per_upload: int = 10

    # Video Settings
    default_video_duration: int = 120  # seconds
    default_video_fps: int = 30
    supported_video_ratios: tuple = ("16:9", "4:3", "1:1")

    # Export Settings
    export_zip_name: str = "AI_Excel_Product"

    # Feature Flags
    enable_video_generation: bool = True
    enable_libreoffice_recalc: bool = False
    debug_mode: bool = False


def get_config() -> AppConfig:
    """Get application configuration from secrets and environment variables."""
    config = AppConfig()

    # Try to get from Streamlit secrets first
    if HAS_STREAMLIT and hasattr(st, 'secrets'):
        try:
            if "GEMINI_API_KEY" in st.secrets:
                config.gemini_api_key = st.secrets["GEMINI_API_KEY"]
            if "GEMINI_MODEL" in st.secrets:
                config.gemini_model = st.secrets["GEMINI_MODEL"]
            if "GEMINI_TIMEOUT" in st.secrets:
                config.gemini_timeout = int(st.secrets["GEMINI_TIMEOUT"])
            if "MAX_UPLOAD_SIZE_MB" in st.secrets:
                config.max_upload_size_mb = int(st.secrets["MAX_UPLOAD_SIZE_MB"])
            if "ENABLE_VIDEO_GENERATION" in st.secrets:
                config.enable_video_generation = st.secrets["ENABLE_VIDEO_GENERATION"].lower() == "true"
            if "DEBUG_MODE" in st.secrets:
                config.debug_mode = st.secrets["DEBUG_MODE"].lower() == "true"
        except Exception:
            pass  # Fall back to environment variables

    # Fall back to environment variables
    if not config.gemini_api_key:
        config.gemini_api_key = os.environ.get("GEMINI_API_KEY")

    env_model = os.environ.get("GEMINI_MODEL")
    if env_model:
        config.gemini_model = env_model

    env_timeout = os.environ.get("GEMINI_TIMEOUT")
    if env_timeout:
        config.gemini_timeout = int(env_timeout)

    env_upload = os.environ.get("MAX_UPLOAD_SIZE_MB")
    if env_upload:
        config.max_upload_size_mb = int(env_upload)

    env_video = os.environ.get("ENABLE_VIDEO_GENERATION")
    if env_video:
        config.enable_video_generation = env_video.lower() == "true"

    env_debug = os.environ.get("DEBUG_MODE")
    if env_debug:
        config.debug_mode = env_debug.lower() == "true"

    return config


def get_workspace_path(config: AppConfig = None) -> Path:
    """Get the workspace directory path, creating it if needed."""
    if config is None:
        config = get_config()

    workspace_path = Path(config.workspace_dir)
    workspace_path.mkdir(parents=True, exist_ok=True)
    return workspace_path


def get_temp_path(config: AppConfig = None) -> Path:
    """Get the temporary directory path, creating it if needed."""
    if config is None:
        config = get_config()

    temp_path = Path(config.temp_dir)
    temp_path.mkdir(parents=True, exist_ok=True)
    return temp_path


# Supported Gemini models (as of knowledge cutoff)
SUPPORTED_GEMINI_MODELS = [
    "gemini-2.0-flash-exp",
    "gemini-1.5-pro",
    "gemini-1.5-flash",
    "gemini-1.0-pro",
]

# Design Themes
DESIGN_THEMES = {
    "Modern Professional": {
        "primary": "#1e3a5f",
        "secondary": "#2c5f8a",
        "accent": "#00a86b",
        "background": "#f8fafc",
        "surface": "#ffffff",
        "text": "#1e293b",
        "text_secondary": "#64748b",
        "border": "#e2e8f0",
        "success": "#059669",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Luxury Minimalist": {
        "primary": "#1a1a2e",
        "secondary": "#16213e",
        "accent": "#e94560",
        "background": "#f5f5f5",
        "surface": "#ffffff",
        "text": "#0f0f0f",
        "text_secondary": "#555555",
        "border": "#dddddd",
        "success": "#2e7d32",
        "warning": "#f57f17",
        "error": "#c62828",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Sage Green": {
        "primary": "#2d5a3d",
        "secondary": "#4a7c59",
        "accent": "#8fb67f",
        "background": "#f0f4f0",
        "surface": "#ffffff",
        "text": "#1a3d2a",
        "text_secondary": "#5a7d6a",
        "border": "#d4e4d4",
        "success": "#2e7d32",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Navy Blue": {
        "primary": "#1e3a5f",
        "secondary": "#2c5f8a",
        "accent": "#3b82f6",
        "background": "#f0f4f8",
        "surface": "#ffffff",
        "text": "#1e293b",
        "text_secondary": "#64748b",
        "border": "#dbeafe",
        "success": "#059669",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Rose Pink": {
        "primary": "#7f1d1d",
        "secondary": "#9f1239",
        "accent": "#f43f5e",
        "background": "#fdf2f8",
        "surface": "#ffffff",
        "text": "#4c0519",
        "text_secondary": "#9d174d",
        "border": "#fce7f3",
        "success": "#059669",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Lavender": {
        "primary": "#4c1d95",
        "secondary": "#6d28d9",
        "accent": "#a855f7",
        "background": "#faf5ff",
        "surface": "#ffffff",
        "text": "#2e1065",
        "text_secondary": "#6b21a8",
        "border": "#e9d5ff",
        "success": "#059669",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Neutral Beige": {
        "primary": "#78716c",
        "secondary": "#a8a29e",
        "accent": "#d6d3d1",
        "background": "#fafaf9",
        "surface": "#ffffff",
        "text": "#292524",
        "text_secondary": "#78716c",
        "border": "#e7e5e4",
        "success": "#059669",
        "warning": "#d97706",
        "error": "#dc2626",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
    "Dark Dashboard": {
        "primary": "#0f172a",
        "secondary": "#1e293b",
        "accent": "#06b6d4",
        "background": "#020617",
        "surface": "#0f172a",
        "text": "#f1f5f9",
        "text_secondary": "#94a3b8",
        "border": "#1e293b",
        "success": "#22c55e",
        "warning": "#facc15",
        "error": "#ef4444",
        "font_family": "Calibri",
        "header_font": "Calibri",
    },
}

# Default theme
DEFAULT_THEME = "Modern Professional"


def get_theme(theme_name: str = DEFAULT_THEME) -> dict:
    """Get theme configuration by name."""
    return DESIGN_THEMES.get(theme_name, DESIGN_THEMES[DEFAULT_THEME])


# Chart color palettes
CHART_PALETTES = {
    "Modern Professional": ["#1e3a5f", "#00a86b", "#2c5f8a", "#d97706", "#dc2626", "#7c3aed", "#06b6d4"],
    "Luxury Minimalist": ["#1a1a2e", "#e94560", "#16213e", "#f57f17", "#2e7d32", "#6d28d9", "#06b6d4"],
    "Sage Green": ["#2d5a3d", "#8fb67f", "#4a7c59", "#d97706", "#dc2626", "#7c3aed", "#06b6d4"],
    "Navy Blue": ["#1e3a5f", "#3b82f6", "#2c5f8a", "#d97706", "#dc2626", "#7c3aed", "#06b6d4"],
    "Rose Pink": ["#7f1d1d", "#f43f5e", "#9f1239", "#d97706", "#059669", "#7c3aed", "#06b6d4"],
    "Lavender": ["#4c1d95", "#a855f7", "#6d28d9", "#d97706", "#059669", "#dc2626", "#06b6d4"],
    "Neutral Beige": ["#78716c", "#a8a29e", "#d6d3d1", "#d97706", "#059669", "#7c3aed", "#06b6d4"],
    "Dark Dashboard": ["#06b6d4", "#22c55e", "#facc15", "#ef4444", "#a855f7", "#f43f5e", "#3b82f6"],
}