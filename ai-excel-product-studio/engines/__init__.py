"""
Engines package for AI Excel Product Studio.
"""

import streamlit as st

# Define get_ai_engine HERE - no imports from ai_engine
def get_ai_engine():
    """Get or create AI engine instance (cached in session state)."""
    if "ai_engine" not in st.session_state:
        # Create inline AIEngine to avoid import issues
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
                return SimpleNamespace(success=False, error="AI engine running in minimal mode")
            
            def generate_workbook_spec(self, **kwargs):
                from types import SimpleNamespace
                return SimpleNamespace(success=False, error="AI not available in minimal mode")
            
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

# Minimal exports
AIEngine = None
AIResponse = None

__all__ = ["AIEngine", "get_ai_engine", "AIResponse"]
