"""
AI Spreadsheet Creator module for AI Excel Product Studio.
Text-to-workbook generation with AI.
"""

import streamlit as st
import json
from typing import Dict, Any, Optional
from datetime import datetime

# Safe imports with fallbacks
try:
    from engines import (
        get_ai_engine, AIResponse,
        create_specification_engine, SpecificationEngine,
        create_excel_engine, ExcelEngine,
        create_preview_engine, PreviewEngine,
        create_validation_engine, ValidationEngine
    )
except ImportError:
    # Fallback if engines not available
    get_ai_engine = None
    AIResponse = None
    create_specification_engine = None
    SpecificationEngine = None
    create_excel_engine = None
    ExcelEngine = None
    create_preview_engine = None
    PreviewEngine = None
    create_validation_engine = None
    ValidationEngine = None

from config import get_config, DESIGN_THEMES, DEFAULT_THEME
from utils.validators import ValidationResult
from utils.helpers import get_timestamp_str


def render():
    """Render the AI Spreadsheet Creator page."""
    st.markdown("## ✨ AI Spreadsheet Creator")
    st.markdown("Describe your Excel product in natural language and let AI generate a complete, professional workbook.")

    # Initialize engines
    if get_ai_engine is None:
        st.error("❌ Engine imports failed. Check engines/__init__.py")
        return

    ai_engine = get_ai_engine()
    spec_engine = create_specification_engine()
    excel_engine = create_excel_engine()
    preview_engine =
