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

# Import and export all engine classes
try:
    from .ai_engine import AIEngine, AIResponse
    from .specification_engine import SpecificationEngine, create_specification_engine
    from .excel_engine import ExcelEngine, create_excel_engine
    from .formula_engine import FormulaEngine, create_formula_engine
    from .chart_engine import ChartEngine, create_chart_engine
    from .preview_engine import PreviewEngine, create_preview_engine
    from .image_engine import ImageEngine, create_image_engine
    from .video_engine import VideoEngine, create_video_engine
    from .pdf_engine import PDFEngine, create_pdf_engine
    from .validation_engine import ValidationEngine, create_validation_engine
    from .export_engine import ExportEngine, create_export_engine
except ImportError:
    # Fallbacks
    AIEngine = AIResponse = None
    SpecificationEngine = create_specification_engine = None
    ExcelEngine = create_excel_engine = None
    FormulaEngine = create_formula_engine = None
    ChartEngine = create_chart_engine = None
    PreviewEngine = create_preview_engine = None
    ImageEngine = create_image_engine = None
    VideoEngine = create_video_engine = None
    PDFEngine = create_pdf_engine = None
    ValidationEngine = create_validation_engine = None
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
