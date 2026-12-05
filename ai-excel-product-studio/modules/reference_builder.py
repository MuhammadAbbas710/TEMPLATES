"""
Reference Image Builder module for AI Excel Product Studio.
Analyze spreadsheet screenshots and recreate workbooks.
"""

import streamlit as st
import base64
from PIL import Image
import io
from typing import Dict, Any, List, Optional

from engines import (
    get_ai_engine, AIResponse,
    create_specification_engine, SpecificationEngine,
    create_excel_engine, ExcelEngine,
    create_preview_engine, PreviewEngine,
    create_validation_engine, ValidationEngine
)
from config import get_config, DESIGN_THEMES, DEFAULT_THEME
from utils.validators import ValidationResult
from utils.helpers import get_timestamp_str
from utils.security import FileValidator, TempFileManager


def render():
    """Render the Reference Image Builder page."""
    st.markdown("## 🖼️ Reference Image Builder")
    st.markdown("Upload spreadsheet screenshots or dashboard images and let AI analyze them to recreate the workbook structure.")

    # Initialize engines
    ai_engine = get_ai_engine()
    spec_engine = create_specification_engine()
    excel_engine = create_excel_engine()
    preview_engine = create_preview_engine()
    validation_engine = create_validation_engine()

    # Check AI availability
    if not ai_engine.is_available():
        st.error("🔴 AI Engine not available. Please configure your Gemini API key in Settings.")
        if st.button("Go to Settings"):
            st.session_state.current_page = "Settings"
            st.rerun()
        return

    # File uploader
    st.markdown("### Upload Reference Images")
    uploaded_files = st.file_uploader(
        "Drag and drop images here, or click to browse",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
        help="Upload up to 10 images of spreadsheets, dashboards, or charts",
        key="ref_image_uploader"
    )

    # Validate files
    validator = FileValidator()
    if uploaded_files:
        valid, errors = validator.validate_multiple_images(uploaded_files)
        if not valid:
            for error in errors:
                st.error(error)
            return

        # Display uploaded images
        st.markdown("### Uploaded Images")
        cols = st.columns(min(len(uploaded_files), 4))
        for idx, file in enumerate(uploaded_files):
            with cols[idx % 4]:
                try:
                    img = Image.open(file)
                    st.image(img, caption=file.name, use_column_width=True)
                except Exception:
                    st.error(f"Cannot display {file.name}")

    # Additional requirements
    st.markdown("### Additional Requirements (Optional)")
    col1, col2 = st.columns(2)

    with col1:
        additional_prompt = st.text_area(
            "Additional Instructions",
            placeholder="Any specific requirements, modifications, or features to add...\n\nExample: Add a summary dashboard sheet, change color theme to sage green, add data validation for status column",
            height=120
        )

        design_theme = st.selectbox(
            "Design Theme",
            options=list(DESIGN_THEMES.keys()),
            index=list(DESIGN_THEMES.keys()).index(DEFAULT_THEME),
            key="ref_design_theme"
        )

    with col2:
        product_name = st.text_input(
            "Product Name",
            placeholder="e.g., Sales Dashboard Pro",
            key="ref_product_name"
        )

        target_platform = st.selectbox(
            "Target Platform",
            options=["excel", "google_sheets"],
            index=0,
            key="ref_target_platform"
        )

        currency = st.selectbox(
            "Currency",
            options=["USD", "EUR", "GBP", "JPY", "CAD", "AUD", "CHF", "CNY", "INR"],
            index=0,
            key="ref_currency"
        )

    # Generate button
    if uploaded_files:
        if st.button("🔍 Analyze Images & Generate Workbook", type="primary", use_container_width=True):
            analyze_and_generate(
                uploaded_files, additional_prompt, design_theme,
                product_name, target_platform, currency,
                ai_engine, spec_engine, excel_engine, preview_engine, validation_engine
            )


def analyze_and_generate(
    uploaded_files: List,
    additional_prompt: str,
    design_theme: str,
    product_name: str,
    target_platform: str,
    currency: str,
    ai_engine,
    spec_engine: SpecificationEngine,
    excel_engine: ExcelEngine,
    preview_engine: PreviewEngine,
    validation_engine: ValidationEngine
):
    """Analyze uploaded images and generate workbook."""
    # Prepare images for AI
    images = []
    for file in uploaded_files:
        file.seek(0)
        images.append(file.read())

    with st.spinner("🤖 AI is analyzing your reference images..."):
        ai_response: AIResponse = ai_engine.analyze_reference_images(
            images=images,
            additional_prompt=additional_prompt,
            design_theme=design_theme
        )

    if not ai_response.success:
        st.error(f"❌ Image analysis failed: {ai_response.error}")
        return

    # Validate and load specification
    spec_result = spec_engine.create_from_ai_response(ai_response)

    if not spec_result.is_valid:
        st.error("❌ Generated specification has errors:")
        for error in spec_result.errors:
            st.error(f"  • {error}")
        if spec_result.warnings:
            for warning in spec_result.warnings:
                st.warning(f"  ⚠ {warning}")

        # Still show the raw response for debugging
        with st.expander("🔍 Raw AI Response (for debugging)"):
            st.json(ai_response.data)
        return

    # Override product name if provided
    if product_name:
        spec = spec_engine.get_spec()
        spec.title = product_name

    st.success("✅ Workbook specification generated from images!")

    # Store in session state
    st.session_state.workbook_spec = spec_engine.get_spec_dict()
    st.session_state.generated_workbook = None
    st.session_state.workbook_previews = {}

    # Display specification preview
    render_spec_preview(spec_engine.get_spec())

    # Generation button
    st.markdown("---")
    if st.button("📊 Generate Excel Workbook", type="primary", use_container_width=True):
        generate_workbook(
            spec_engine.get_spec(), excel_engine, preview_engine, validation_engine
        )


def render_spec_preview(spec):
    """Render a preview of the workbook specification."""
    st.markdown("### 📋 Specification Preview")

    col1, col2 = st.columns([1, 1])

    with col1:
        st.markdown(f"**Title:** {spec.title}")
        st.markdown(f"**Description:** {spec.description}")
        st.markdown(f"**Theme:** {spec.design_theme}")
        st.markdown(f"**Currency:** {spec.currency}")
        st.markdown(f"**Platform:** {spec.target_platform}")
        st.markdown(f"**Worksheets:** {len(spec.worksheets)}")

    with col2:
        if spec.user_instructions:
            with st.expander("📖 User Instructions"):
                st.markdown(spec.user_instructions)

    # Worksheet details
    for i, ws in enumerate(spec.worksheets):
        with st.expander(f"📄 {ws.name} — {ws.purpose}"):
            col1, col2 = st.columns(2)

            with col1:
                st.markdown("**Columns:**")
                for col in ws.columns:
                    badge = ""
                    if col.formula:
                        badge = " `fx`"
                    if col.validation:
                        badge += " `▼`"
                    st.markdown(f"  • **{col.name}** ({col.data_type.value}){badge}")
                    if col.description:
                        st.caption(col.description)
                    if col.formula:
                        st.code(col.formula, language="excel")

            with col2:
                if ws.charts:
                    st.markdown("**Charts:**")
                    for chart in ws.charts:
                        st.markdown(f"  • {chart.get('title', 'Chart')} ({chart.get('type', 'column').title()})")

                if ws.tables:
                    st.markdown("**Tables:**")
                    for table in ws.tables:
                        st.markdown(f"  • {table.get('name', 'Table')}")

                if ws.kpis:
                    st.markdown("**KPIs:**")
                    for kpi in ws.kpis:
                        st.markdown(f"  • {kpi.get('label', 'KPI')}")


def generate_workbook(spec, excel_engine: ExcelEngine, preview_engine: PreviewEngine, validation_engine: ValidationEngine):
    """Generate the actual Excel workbook from specification."""
    with st.spinner("📊 Creating Excel workbook..."):
        result = excel_engine.generate_workbook(spec)

    if not result.is_valid:
        st.error("❌ Workbook generation failed:")
        for error in result.errors:
            st.error(f"  • {error}")
        if result.warnings:
            for warning in result.warnings:
                st.warning(f"  ⚠ {warning}")
        return

    workbook = result.data["workbook"]

    # Validate generated workbook
    workbook_bytes = excel_engine.get_workbook_bytes()
    val_result = validation_engine.validate_workbook_bytes(workbook_bytes)

    # Store in session state
    st.session_state.generated_workbook = workbook_bytes
    st.session_state.workbook_previews = preview_engine.generate_workbook_preview(workbook_bytes)

    # Update stats
    st.session_state.session_stats['workbooks_created'] += 1
    project_info = {
        'id': get_timestamp_str(),
        'name': spec.title,
        'date': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'sheets': len(spec.worksheets),
        'charts': sum(len(ws.charts) for ws in spec.worksheets),
        'size': f"{len(workbook_bytes) / 1024:.1f} KB",
        'source': 'reference_images'
    }
    st.session_state.session_stats['projects'].append(project_info)

    # Show results
    st.success("✅ Workbook generated successfully!")

    # Validation results
    if val_result.errors:
        st.error("⚠️ Validation found issues:")
        for error in val_result.errors:
            st.error(f"  • {error}")
    if val_result.warnings:
        st.warning("Validation warnings:")
        for warning in val_result.warnings:
            st.warning(f"  ⚠ {warning}")

    # Preview
    render_workbook_preview(st.session_state.workbook_previews)

    # Download button
    st.markdown("---")
    col1, col2, col3 = st.columns(3)

    with col1:
        st.download_button(
            "📥 Download Workbook (.xlsx)",
            data=workbook_bytes,
            file_name=f"{spec.title.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    with col2:
        if st.button("🎨 Generate Thumbnails", use_container_width=True):
            st.session_state.current_page = "Etsy Thumbnail Studio"
            st.rerun()

    with col3:
        if st.button("📄 Generate PDF Guide", use_container_width=True):
            st.session_state.current_page = "PDF Guide Generator"
            st.rerun()


def render_workbook_preview(previews: Dict[str, Any]):
    """Render workbook preview with worksheet tabs."""
    if not previews or "worksheets" not in previews:
        st.info("No preview available")
        return

    st.markdown("### 👁️ Workbook Preview")

    sheet_names = list(previews["worksheets"].keys())
    tabs = st.tabs(sheet_names)

    for tab, sheet_name in zip(tabs, sheet_names):
        with tab:
            ws_data = previews["worksheets"][sheet_name]

            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Rows", ws_data.get("max_row", 0))
            with col2:
                st.metric("Columns", ws_data.get("max_column", 0))
            with col3:
                st.metric("Charts", len(ws_data.get("charts", [])))
            with col4:
                st.metric("Tables", len(ws_data.get("tables", [])))

            if ws_data.get("rows"):
                headers = [h["name"] for h in ws_data.get("headers", [])]
                rows = ws_data.get("rows", [])
                display_rows = rows[:20]

                import pandas as pd
                df = pd.DataFrame(display_rows, columns=headers)
                st.dataframe(df, use_container_width=True, hide_index=True)

                if len(rows) > 20:
                    st.caption(f"Showing 20 of {len(rows)} rows")

            if ws_data.get("charts"):
                st.markdown("**Charts:**")
                for chart in ws_data["charts"]:
                    st.markdown(f"  • {chart.get('title', 'Chart')} ({chart.get('type', 'unknown')})")

            if "thumbnails" in previews and sheet_name in previews["thumbnails"]:
                thumb_b64 = previews["thumbnails"][sheet_name]
                st.image(f"data:image/png;base64,{thumb_b64}", caption=f"{sheet_name} preview")


# Import datetime at top
from datetime import datetime