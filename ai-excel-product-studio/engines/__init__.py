"""
Engines package for AI Excel Product Studio.
"""

# Define get_ai_engine HERE so it always exists
import streamlit as st

def get_ai_engine():
    """Get or create AI engine instance (cached in session state)."""
    if "ai_engine" not in st.session_state:
        from engines.ai_engine import AIEngine
        st.session_state.ai_engine = AIEngine()
    return st.session_state.ai_engine

# Try to import other components
try:
    from .ai_engine import AIEngine, AIResponse
except ImportError:
    AIEngine = None
    AIResponse = None

__all__ = ["AIEngine", "get_ai_engine", "AIResponse"]
