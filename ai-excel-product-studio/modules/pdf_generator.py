"""
PDF Guide Generator module for AI Excel Product Studio.
Generate professional PDF user guides for workbooks.
"""

import streamlit as st
import base64
from typing import Dict, Any, Optional
from datetime import datetime

from engines import (
    get_ai_engine, AIResponse,
    create_pdf_engine, PDFEngine,
    create_preview_engine, PreviewEngine
)
from config import get_config
from utils.helpers import get_timestamp_str


def render():
    """Render the PDF Guide Generator page."""
    st.markdown("## 📄 PDF Guide Generator")
    st.markdown("Create professional user manuals and documentation for your Excel workbooks.")

    # Initialize engines
    ai_engine = get_ai_engine()
    pdf_engine = create_pdf_engine()
    preview_engine = create_preview_engine()

    # Check AI availability
    if not ai_engine.is_available():
        st.error("🔴 AI Engine not available. Please configure your Gemini API key in Settings.")
        if st.button("Go to Settings"):
            st.session_state.current_page = "Settings"
            st.rerun()
        return

    # Check if we have a workbook
    if 'workbook_spec' not in st.session_state or not st.session_state.workbook_spec:
        st.warning("⚠️ No workbook specification loaded. Create a workbook first.")
        col1, col2 = st.columns(2)
        with col1:
            if st.button("✨ Create New Workbook", use_container_width=True):
                st.session_state.current_page = "AI Spreadsheet Creator"
                st.rerun()
        with col2:
            if st.button("📁 Upload Workbook", use_container_width=True):
                st.session_state.current_page = "Upload & Improve Workbook"
                st.rerun()
        return

    workbook_spec = st.session_state.workbook_spec

    # Configuration
    st.markdown("### 📋 Guide Configuration")

    col1, col2 = st.columns(2)

    with col1:
        include_toc = st.checkbox("Include Table of Contents", value=True)
        include_screenshots = st.checkbox("Include Worksheet Screenshots", value=True,
                                           help="Requires generated workbook for screenshots")
        include_formulas = st.checkbox("Include Formula Reference", value=True)
        include_troubleshooting = st.checkbox("Include Troubleshooting", value=True)

    with col2:
        guide_title = st.text_input("Guide Title", value=f"{workbook_spec.get('title', 'Workbook')} User Guide")
        brand_name = st.text_input("Brand Name", value="AI Excel Product Studio")
        version = st.text_input("Version", value="1.0.0")

        # Theme for PDF styling
        from config import DESIGN_THEMES
        pdf_theme = st.selectbox(
            "PDF Theme",
            options=list(DESIGN_THEMES.keys()),
            index=0
        )

    # Preview structure
    st.markdown("### 📖 Guide Structure Preview")

    structure_items = [
        ("1. Cover Page", "Title, description, version, branding"),
        ("2. Table of Contents", "Auto-generated from sections"),
        ("3. Getting Started", "System requirements, opening, enabling content"),
        ("4. Worksheet Guide", f"Details for {len(workbook_spec.get('worksheets', []))} worksheets"),
        ("5. Data Entry Instructions", "Column-by-column entry guide with validation rules"),
        ("6. Formula Reference", "All formulas documented with explanations"),
        ("7. Dashboard Guide", "KPIs, charts, and dashboard usage"),
        ("8. Customization Guide", "Theme, columns, dropdowns, protection"),
        ("9. Troubleshooting", "Common issues and solutions"),
        ("10. Compatibility", "Platform and feature support matrix"),
    ]

    for num, (title, desc) in enumerate(structure_items, 1):
        st.markdown(f"  {num}. **{title}** — {desc}")

    # Generate button
    if st.button("📄 Generate PDF Guide", type="primary", use_container_width=True):
        generate_pdf_guides(
            workbook_spec, include_toc, include_screenshots,
            include_formulas, include_troubleshooting,
            guide_title, brand_name, version, pdf_theme,
            pdf_engine, preview_engine
        )

    # Display results
    if 'pdf_guide' in st.session_state and st.session_state.pdf_guide:
        pdf_data = st.session_state.pdf_guide

        st.markdown("---")
        st.markdown("### 📥 Downloads")

        col1, col2 = st.columns(2)

        with col1:
            if pdf_data.get('user_guide'):
                st.download_button(
                    "📖 Download User Guide (PDF)",
                    data=pdf_data['user_guide'],
                    file_name=f"{workbook_spec.get('title', 'Workbook').replace(' ', '_')}_User_Guide.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )

        with col2:
            if pdf_data.get('setup_instructions'):
                st.download_button(
                    "🚀 Download Setup Instructions (PDF)",
                    data=pdf_data['setup_instructions'],
                    file_name=f"{workbook_spec.get('title', 'Workbook').replace(' ', '_')}_Setup.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )

        # Show preview info
        if pdf_data.get('pages'):
            st.success(f"✅ Generated {pdf_data['pages']} page guide!")
            st.info("Open the downloaded PDF to view the complete guide.")


def generate_pdf_guides(
    workbook_spec: Dict[str, Any],
    include_toc: bool,
    include_screenshots: bool,
    include_formulas: bool,
    include_troubleshooting: bool,
    guide_title: str,
    brand_name: str,
    version: str,
    pdf_theme: str,
    pdf_engine: PDFEngine,
    preview_engine: PreviewEngine
):
    """Generate PDF guides."""
    # Get workbook screenshots if available
    screenshots = {}
    if include_screenshots and 'generated_workbook' in st.session_state and st.session_state.generated_workbook:
        with st.spinner("📸 Capturing workbook screenshots..."):
            preview_result = preview_engine.generate_workbook_preview(st.session_state.generated_workbook)
            if 'thumbnails' in preview_result:
                screenshots = preview_result['thumbnails']

    # Configure PDF engine
    from engines.pdf_engine import PDFConfig
    pdf_config = PDFConfig(
        theme_name=pdf_theme,
        brand_name=brand_name,
        include_toc=include_toc,
        include_screenshots=include_screenshots,
    )
    pdf_engine.pdf_config = pdf_config

    with st.spinner("🤖 AI is generating guide content..."):
        # Generate content using AI
        ai_engine = get_ai_engine()
        content_response = ai_engine.generate_pdf_content(workbook_spec)

        # For now, use built-in generation (AI content would enhance this)
        # The PDFEngine.generate_user_guide handles the full generation

        # Generate User Guide
        user_guide_bytes = pdf_engine.generate_user_guide(
            workbook_spec=workbook_spec,
            pdf_config=pdf_config,
            screenshots=screenshots
        )

        # Generate Setup Instructions
        setup_instructions_bytes = pdf_engine.generate_setup_instructions(workbook_spec)

    # Store results
    st.session_state.pdf_guide = {
        'user_guide': user_guide_bytes,
        'setup_instructions': setup_instructions_bytes,
        'pages': estimate_pages(user_guide_bytes),
        'generated_at': datetime.now().isoformat()
    }

    st.success("✅ PDF guides generated successfully!")
    st.rerun()


def estimate_pages(pdf_bytes: bytes) -> int:
    """Estimate number of pages in PDF."""
    # Rough estimation based on file size
    # Average PDF page ~50-100KB
    size_kb = len(pdf_bytes) / 1024
    return max(1, int(size_kb / 75))