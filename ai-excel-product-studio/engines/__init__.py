"""
Engines package for AI Excel Product Studio.
"""

import streamlit as st

# Define get_ai_engine HERE - imports from ai_engine
def get_ai_engine():
    """Get or create AI engine instance (cached in session state)."""
    if "ai_engine" not in st.session_state:
        from engines.ai_engine import AIEngine
        st.session_state.ai_engine = AIEngine()
    return st.session_state.ai_engine

# Import and export all REAL engine classes
try:
    from .ai_engine import AIEngine, AIResponse
except ImportError:
    AIEngine = AIResponse = None

try:
    from .specification_engine import SpecificationEngine, create_specification_engine
except ImportError:
    SpecificationEngine = create_specification_engine = None

try:
    from .excel_engine import ExcelEngine, create_excel_engine
except ImportError:
    ExcelEngine = create_excel_engine = None

try:
    from .formula_engine import FormulaEngine, create_formula_engine
except ImportError:
    FormulaEngine = create_formula_engine = None

try:
    from .chart_engine import ChartEngine, create_chart_engine
except ImportError:
    ChartEngine = create_chart_engine = None

try:
    from .preview_engine import PreviewEngine, create_preview_engine
except ImportError:
    PreviewEngine = create_preview_engine = None

try:
    from .image_engine import ImageEngine, create_image_engine
except ImportError:
    ImageEngine = create_image_engine = None

try:
    from .video_engine import VideoEngine, create_video_engine
except ImportError:
    VideoEngine = create_video_engine = None

try:
    from .pdf_engine import PDFEngine, create_pdf_engine
except ImportError:
    PDFEngine = create_pdf_engine = None

try:
    from .validation_engine import ValidationEngine, create_validation_engine
except ImportError:
    ValidationEngine = create_validation_engine = None

try:
    from .export_engine import ExportEngine, create_export_engine
except ImportError:
    ExportEngine = create_export_engine = None

__all__ = [
    "AIEngine", "get_ai_engine", "AIResponse",
    "SpecificationEngine", "create_specification_engine",
    "ExcelEngine", "create_excel_engine",
    "FormulaEngine", "create_formula_engine",
    "ChartEngine", "create_chart_engine",
    "PreviewEngine", "create_preview_engine",
    "ImageEngine", "create_image_engine",
    "VideoEngine", "create_video_engine",
    "PDFEngine", "create_pdf_engine",
    "ValidationEngine", "create_validation_engine",
    "ExportEngine", "create_export_engine",
]
