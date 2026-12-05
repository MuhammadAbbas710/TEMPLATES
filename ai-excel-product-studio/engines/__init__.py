"""
Engines package for AI Excel Product Studio.
"""

import streamlit as st

# Define get_ai_engine HERE - no external imports
def get_ai_engine():
    """Get or create AI engine instance (cached in session state)."""
    if "ai_engine" not in st.session_state:
        class _AIEngine:
            def __init__(self):
                import os
                self.config = type('Config', (), {
                    'gemini_api_key': os.environ.get("GEMINI_API_KEY"),
                    'gemini_model': os.environ.get("GEMINI_MODEL", "gemini-2.0-flash-exp"),
                    'gemini_timeout': 60,
                    'gemini_max_retries': 3,
                })()
                self.client = None
            
            def is_available(self):
                return False
            
            def test_connection(self):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI engine running in minimal mode - check imports")
            
            def generate_workbook_spec(self, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI engine not fully loaded - check engines/ai_engine.py imports")
            
            def analyze_reference_images(self, *args, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available")
            
            def generate_editing_plan(self, *args, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available")
            
            def generate_dashboard_recommendations(self, *args, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available")
            
            def generate_tutorial_script(self, *args, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available")
            
            def generate_pdf_content(self, *args, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available")
        
        st.session_state.ai_engine = _AIEngine()
    return st.session_state.ai_engine

# Minimal exports - define classes here to avoid import issues
class AIEngine:
    pass

class AIResponse:
    pass

class SpecificationEngine:
    pass

class ExcelEngine:
    pass

class FormulaEngine:
    pass

class ChartEngine:
    pass

class PreviewEngine:
    pass

class ImageEngine:
    pass

class VideoEngine:
    pass

class PDFEngine:
    pass

class ValidationEngine:
    pass

class ExportEngine:
    pass

# Factory functions
def create_specification_engine():
    return SpecificationEngine()

def create_excel_engine():
    return ExcelEngine()

def create_workbook_editor():
    return None

def create_formula_engine():
    return FormulaEngine()

def create_chart_engine():
    return ChartEngine()

def create_preview_engine():
    return PreviewEngine()

def create_image_engine():
    return ImageEngine()

def create_video_engine():
    return VideoEngine()

def create_pdf_engine():
    return PDFEngine()

def create_validation_engine():
    return ValidationEngine()

def create_export_engine():
    return ExportEngine()

__all__ = [
    "AIEngine", "get_ai_engine", "AIResponse",
    "SpecificationEngine", "create_specification_engine",
    "ExcelEngine", "WorkbookEditor", "create_excel_engine", "create_workbook_editor",
    "FormulaEngine", "create_formula_engine", "FormulaTemplate", "FormulaCategory",
    "ChartEngine", "create_chart_engine", "ChartConfig", "ChartStyle",
    "PreviewEngine", "create_preview_engine",
    "ImageEngine", "create_image_engine", "ImageConfig", "ImageType", "AspectRatio",
    "VideoEngine", "create_video_engine", "VideoConfig", "VideoScene",
    "PDFEngine", "create_pdf_engine", "PDFConfig",
    "ValidationEngine", "create_validation_engine", "ValidationIssue",
    "ExportEngine", "create_export_engine", "ExportFile", "ExportManifest",
]
