"""
Home Dashboard module for AI Excel Product Studio.
"""

import streamlit as st
from config import get_config, DESIGN_THEMES


def render():
    """Render the home dashboard (called from app.py)."""
    # This is handled by app.py's render_home_dashboard
    pass


def render_metric_card(icon: str, label: str, value: str, delta: str = None):
    """Render a metric card."""
    st.markdown(f"""
    <div class="metric-card">
        <span class="icon">{icon}</span>
        <h3>{label}</h3>
        <p class="value">{value}</p>
        {f'<p style="color: var(--success); font-size: 0.875rem; margin-top: 0.5rem;">{delta}</p>' if delta else ''}
    </div>
    """, unsafe_allow_html=True)