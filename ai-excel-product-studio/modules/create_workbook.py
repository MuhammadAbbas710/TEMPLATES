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
    preview_engine = create_preview_engine()
    validation_engine = create_validation_engine()

    # Check AI availability
    if not ai_engine.is_available():
        st.error("🔴 AI Engine not available. Please configure your Gemini API key in Settings.")
        if st.button("Go to Settings"):
            st.session_state.current_page = "Settings"
            st.rerun()
        return

    # Input form
    with st.form("workbook_creation_form"):
        col1, col2 = st.columns([2, 1])

        with col1:
            product_name = st.text_input(
                "Product Name *",
                placeholder="e.g., Monthly Budget Tracker",
                help="A clear, descriptive name for your workbook product"
            )

            product_description = st.text_area(
                "Product Description *",
                placeholder="Describe what this workbook does and who it's for...",
                height=100,
                help="Brief overview of the workbook's purpose and target audience"
            )

            detailed_prompt = st.text_area(
                "Detailed Requirements *",
                placeholder="Describe the worksheets, columns, formulas, charts, and features you need...\n\nExample: Create a financial tracker with 3 sheets: 1) Transactions (date, category, amount, type), 2) Budget (category, budgeted, actual, variance), 3) Dashboard (KPIs for income, expenses, savings rate, charts for monthly trends and category breakdown)",
                height=200,
                help="Be specific about worksheets, columns, formulas, validations, charts, and any special features"
            )

            target_audience = st.text_input(
                "Target Audience",
                placeholder="e.g., Small business owners, freelancers, students",
                help="Who will use this workbook?"
            )

        with col2:
            st.markdown("### Settings")

            num_worksheets = st.slider(
                "Number of Worksheets",
                min_value=1,
                max_value=10,
                value=3,
                help="Approximate number of worksheets to create"
            )

            design_theme = st.selectbox(
                "Design Theme",
                options=list(DESIGN_THEMES.keys()),
                index=list(DESIGN_THEMES.keys()).index(DEFAULT_THEME),
                help="Visual theme for the workbook"
            )

            currency = st.selectbox(
                "Currency",
                options=["USD", "EUR", "GBP", "JPY", "CAD", "AUD", "CHF", "CNY", "INR"],
                index=0,
                help="Default currency for monetary values"
            )

            target_platform = st.selectbox(
                "Target Platform",
                options=["excel", "google_sheets"],
                index=0,
                help="Primary platform for the workbook"
            )

            sample_data = st.checkbox(
                "Include Sample Data",
                value=True,
                help="Generate realistic sample data for demonstration"
            )

            sample_rows = st.number_input(
                "Sample Data Rows",
                min_value=5,
                max_value=50,
                value=10,
                disabled=not sample_data
            )

        submitted = st.form_submit_button("🚀 Generate Workbook", type="primary", use_container_width=True)

    # Process form submission
    if submitted:
        if not product_name or not product_description or not detailed_prompt:
            st.error("Please fill in all required fields (marked with *)")
            return

        with st.spinner("🤖 AI is analyzing your requirements and creating the workbook specification..."):
            # Generate specification
            ai_response: AIResponse = ai_engine.generate_workbook_spec(
                product_name=product_name,
                product_description=product_description,
                detailed_prompt=detailed_prompt,
                target_audience=target_audience,
                num_worksheets=num_worksheets,
                design_theme=design_theme,
                currency=currency,
                target_platform=target_platform,
                sample_data_option=sample_data,
            )

        if not ai_response.success:
            st.error(f"❌ Generation failed: {ai_response.error}")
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
            return

        # Show success and specification preview
        st.success("✅ Workbook specification generated successfully!")

        # Store in session state
        st.session_state.workbook_spec = spec_engine.get_spec_dict()
        st.session_state.generated_workbook = None
        st.session_state.workbook_previews = {}

        # Display specification preview
        render_spec_preview(spec_engine.get_spec())

        # Generation button
        st.markdown("---")
        if st.button("📊 Generate Excel Workbook", type="primary", use_container_width=True):
            generate_workbook(spec_engine.get_spec(), excel_engine, preview_engine, validation_engine)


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
        # Generate workbook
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
        'size': f"{len(workbook_bytes) / 1024:.1f} KB"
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

    # Create tabs for each worksheet
    sheet_names = list(previews["worksheets"].keys())
    tabs = st.tabs(sheet_names)

    for tab, sheet_name in zip(tabs, sheet_names):
        with tab:
            ws_data = previews["worksheets"][sheet_name]

            # Show basic info
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Rows", ws_data.get("max_row", 0))
            with col2:
                st.metric("Columns", ws_data.get("max_column", 0))
            with col3:
                st.metric("Charts", len(ws_data.get("charts", [])))
            with col4:
                st.metric("Tables", len(ws_data.get("tables", [])))

            # Show data table
            if ws_data.get("rows"):
                headers = [h["name"] for h in ws_data.get("headers", [])]
                rows = ws_data.get("rows", [])

                # Limit display
                display_rows = rows[:20]

                import pandas as pd
                df = pd.DataFrame(display_rows, columns=headers)
                st.dataframe(df, use_container_width=True, hide_index=True)

                if len(rows) > 20:
                    st.caption(f"Showing 20 of {len(rows)} rows")

            # Show charts info
            if ws_data.get("charts"):
                st.markdown("**Charts:**")
                for chart in ws_data["charts"]:
                    st.markdown(f"  • {chart.get('title', 'Chart')} ({chart.get('type', 'unknown')})")

            # Show thumbnail if available
            if "thumbnails" in previews and sheet_name in previews["thumbnails"]:
                import base64
                thumb_b64 = previews["thumbnails"][sheet_name]
                st.image(f"data:image/png;base64,{thumb_b64}", caption=f"{sheet_name} preview")
