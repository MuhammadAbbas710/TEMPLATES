"""
Dashboard & Chart Studio module for AI Excel Product Studio.
Create and customize dashboards with charts and KPIs.
"""

import streamlit as st
import json
from typing import Dict, Any, List, Optional
from datetime import datetime

from engines import (
    get_ai_engine, AIResponse,
    create_specification_engine, SpecificationEngine,
    create_excel_engine, ExcelEngine,
    create_chart_engine, ChartEngine,
    create_preview_engine, PreviewEngine,
    create_validation_engine, ValidationEngine
)
from config import get_config, DESIGN_THEMES, DEFAULT_THEME, CHART_PALETTES
from utils.validators import ChartType, ValidationResult
from utils.helpers import get_timestamp_str


def render():
    """Render the Dashboard & Chart Studio page."""
    st.markdown("## 📈 Dashboard & Chart Studio")
    st.markdown("Create professional dashboards with KPIs, charts, and visualizations for your workbooks.")

    # Initialize engines
    ai_engine = get_ai_engine()
    spec_engine = create_specification_engine()
    excel_engine = create_excel_engine()
    chart_engine = create_chart_engine()
    preview_engine = create_preview_engine()
    validation_engine = create_validation_engine()

    # Check if we have a workbook spec
    if 'workbook_spec' not in st.session_state or not st.session_state.workbook_spec:
        st.warning("⚠️ No workbook specification loaded. Create a workbook first or upload one.")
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

    # Load spec
    spec_dict = st.session_state.workbook_spec
    spec_result = spec_engine.create_from_dict(spec_dict)

    if not spec_result.is_valid:
        st.error("Invalid workbook specification")
        return

    spec = spec_engine.get_spec()

    # Tabs for different functions
    tab1, tab2, tab3, tab4 = st.tabs(["📊 Dashboard Builder", "📈 Chart Creator", "🎯 KPI Designer", "🤖 AI Recommendations"])

    with tab1:
        render_dashboard_builder(spec, spec_engine, excel_engine, preview_engine, validation_engine)

    with tab2:
        render_chart_creator(spec, spec_engine, chart_engine, excel_engine, preview_engine)

    with tab3:
        render_kpi_designer(spec, spec_engine, excel_engine, preview_engine)

    with tab4:
        render_ai_recommendations(spec, ai_engine, spec_engine, excel_engine, preview_engine)


def render_dashboard_builder(spec, spec_engine, excel_engine, preview_engine, validation_engine):
    """Render dashboard builder interface."""
    st.markdown("### Dashboard Builder")
    st.markdown("Design a dashboard worksheet with KPIs, charts, and navigation.")

    # Dashboard configuration
    with st.form("dashboard_form"):
        col1, col2 = st.columns(2)

        with col1:
            dashboard_name = st.text_input("Dashboard Name", value="Dashboard")
            dashboard_purpose = st.text_area("Purpose", value="Main dashboard with key metrics and charts")

            # KPIs
            st.markdown("#### KPIs")
            kpi_count = st.number_input("Number of KPIs", min_value=1, max_value=8, value=4)
            kpis = []
            for i in range(int(kpi_count)):
                with st.expander(f"KPI {i+1}"):
                    kpi_label = st.text_input(f"Label", value=f"KPI {i+1}", key=f"kpi_label_{i}")
                    kpi_formula = st.text_input(f"Formula", value=f"=SUM(Data!C:C)", key=f"kpi_formula_{i}")
                    kpi_format = st.selectbox(f"Format", ["currency", "number", "percentage"], key=f"kpi_format_{i}")
                    kpis.append({"label": kpi_label, "formula": kpi_formula, "format": kpi_format})

        with col2:
            # Charts
            st.markdown("#### Charts")
            chart_count = st.number_input("Number of Charts", min_value=0, max_value=6, value=2)
            charts = []
            for i in range(int(chart_count)):
                with st.expander(f"Chart {i+1}"):
                    chart_title = st.text_input(f"Title", value=f"Chart {i+1}", key=f"chart_title_{i}")
                    chart_type = st.selectbox(f"Type", [ct.value for ct in ChartType], key=f"chart_type_{i}")
                    chart_data_range = st.text_input(f"Data Range", value="A1:D10", key=f"chart_range_{i}")
                    chart_x_axis = st.text_input(f"X-Axis Title", value="Category", key=f"chart_x_{i}")
                    chart_y_axis = st.text_input(f"Y-Axis Title", value="Value", key=f"chart_y_{i}")
                    charts.append({
                        "title": chart_title,
                        "type": chart_type,
                        "data_range": chart_data_range,
                        "x_axis_title": chart_x_axis,
                        "y_axis_title": chart_y_axis
                    })

            # Navigation
            st.markdown("#### Navigation")
            add_nav = st.checkbox("Add navigation links to other sheets")
            nav_links = []
            if add_nav:
                for ws in spec.worksheets:
                    if st.checkbox(f"Link to {ws.name}", key=f"nav_{ws.name}"):
                        nav_links.append({"target": ws.name, "label": f"Go to {ws.name}"})

        submitted = st.form_submit_button("➕ Add/Update Dashboard", type="primary")

    if submitted:
        # Check if dashboard already exists
        existing_idx = next((i for i, ws in enumerate(spec.worksheets) if ws.name == dashboard_name), None)

        from utils.validators import WorksheetSpec, ColumnSpec, DataType
        ws_spec = WorksheetSpec(
            name=dashboard_name,
            purpose=dashboard_purpose,
            columns=[
                ColumnSpec(name="Metric", data_type=DataType.TEXT),
                ColumnSpec(name="Value", data_type=DataType.NUMBER),
            ],
            kpis=kpis,
            charts=charts,
            navigation_links=nav_links,
            tab_color="4472C4"
        )

        if existing_idx is not None:
            result = spec_engine.update_worksheet(dashboard_name, **ws_spec.model_dump())
        else:
            result = spec_engine.add_worksheet(ws_spec, position=0)  # Add as first sheet

        if result.is_valid:
            st.success(f"✅ Dashboard '{dashboard_name}' {'updated' if existing_idx is not None else 'added'}!")
            st.session_state.workbook_spec = spec_engine.get_spec_dict()
            st.rerun()
        else:
            for error in result.errors:
                st.error(f"❌ {error}")

    # Preview current dashboard if exists
    dashboard_sheets = [ws for ws in spec.worksheets if 'dash' in ws.name.lower() or 'summary' in ws.name.lower()]
    if dashboard_sheets:
        st.markdown("---")
        st.markdown("### Current Dashboard Sheets")
        for ws in dashboard_sheets:
            with st.expander(f"📄 {ws.name}"):
                st.markdown(f"**Purpose:** {ws.purpose}")
                if ws.kpis:
                    st.markdown("**KPIs:**")
                    for kpi in ws.kpis:
                        st.markdown(f"  • {kpi.get('label', 'KPI')}: `{kpi.get('formula', 'N/A')}` ({kpi.get('format', 'number')})")
                if ws.charts:
                    st.markdown("**Charts:**")
                    for chart in ws.charts:
                        st.markdown(f"  • {chart.get('title', 'Chart')} ({chart.get('type', 'column').title()})")


def render_chart_creator(spec, spec_engine, chart_engine, excel_engine, preview_engine):
    """Render chart creator interface."""
    st.markdown("### Chart Creator")
    st.markdown("Add charts to any worksheet in your workbook.")

    # Select worksheet
    sheet_names = [ws.name for ws in spec.worksheets]
    selected_sheet = st.selectbox("Select Worksheet", sheet_names, key="chart_sheet_select")

    if not selected_sheet:
        return

    ws = next(w for w in spec.worksheets if w.name == selected_sheet)

    # Show available data columns
    st.markdown("#### Available Columns")
    col_names = [col.name for col in ws.columns]
    st.write(", ".join(col_names))

    # Chart configuration
    with st.form("chart_form"):
        col1, col2 = st.columns(2)

        with col1:
            chart_title = st.text_input("Chart Title", value="New Chart")
            chart_type = st.selectbox("Chart Type", [ct.value for ct in ChartType])

            # Data range helper
            st.markdown("**Data Range** (e.g., A1:D10 or A:D)")
            data_range = st.text_input("Data Range", value="A1:D10")

            # Category and value columns
            category_col = st.selectbox("Category Column (X-axis)", col_names, key="chart_cat_col")
            value_cols = st.multiselect("Value Columns (Y-axis)", col_names, key="chart_val_cols")

        with col2:
            x_axis_title = st.text_input("X-Axis Title", value=category_col)
            y_axis_title = st.text_input("Y-Axis Title", value="Values")
            show_legend = st.checkbox("Show Legend", value=True)
            show_data_labels = st.checkbox("Show Data Labels", value=False)
            chart_position = st.text_input("Position (cell)", value="F2")

            # Styling
            theme = st.selectbox("Style", ["Modern Professional", "Minimal", "Colorful", "Dark"])

        submitted = st.form_submit_button("➕ Add Chart", type="primary")

    if submitted:
        if not value_cols:
            st.error("Please select at least one value column")
            return

        # Build chart spec
        chart_spec = {
            "type": chart_type,
            "title": chart_title,
            "data_range": data_range,
            "category_range": f"{category_col}1:{category_col}100",
            "value_range": f"{value_cols[0]}1:{value_cols[-1]}100" if value_cols else "",
            "x_axis_title": x_axis_title,
            "y_axis_title": y_axis_title,
            "position": chart_position,
            "show_legend": show_legend,
            "show_data_labels": show_data_labels,
        }

        result = spec_engine.add_chart(selected_sheet, chart_spec)

        if result.is_valid:
            st.success(f"✅ Chart '{chart_title}' added to {selected_sheet}!")
            st.session_state.workbook_spec = spec_engine.get_spec_dict()
            st.rerun()
        else:
            for error in result.errors:
                st.error(f"❌ {error}")

    # Show existing charts
    if ws.charts:
        st.markdown("---")
        st.markdown("### Existing Charts")
        for i, chart in enumerate(ws.charts):
            with st.expander(f"📊 {chart.get('title', f'Chart {i+1}')} ({chart.get('type', 'column').title()})"):
                st.json(chart)
                if st.button(f"Remove", key=f"remove_chart_{i}"):
                    result = spec_engine.remove_chart(selected_sheet, i)
                    if result.is_valid:
                        st.session_state.workbook_spec = spec_engine.get_spec_dict()
                        st.rerun()


def render_kpi_designer(spec, spec_engine, excel_engine, preview_engine):
    """Render KPI designer interface."""
    st.markdown("### KPI Designer")
    st.markdown("Add Key Performance Indicators to your dashboard worksheets.")

    # Select dashboard worksheet
    dashboard_sheets = [ws for ws in spec.worksheets if 'dash' in ws.name.lower() or 'summary' in ws.name.lower() or 'report' in ws.name.lower()]
    if not dashboard_sheets:
        dashboard_sheets = spec.worksheets

    sheet_names = [ws.name for ws in dashboard_sheets]
    selected_sheet = st.selectbox("Select Dashboard Sheet", sheet_names, key="kpi_sheet_select")

    if not selected_sheet:
        return

    ws = next(w for w in spec.worksheets if w.name == selected_sheet)

    # KPI configuration
    with st.form("kpi_form"):
        st.markdown("#### Add New KPI")

        col1, col2, col3 = st.columns(3)
        with col1:
            kpi_name = st.text_input("KPI Name (internal)", value="kpi_new")
            kpi_label = st.text_input("Display Label", value="New KPI")
        with col2:
            kpi_formula = st.text_input("Formula", value="=SUM(Data!C:C)")
            kpi_format = st.selectbox("Format", ["currency", "number", "percentage"])
        with col3:
            kpi_description = st.text_area("Description", value="")

        submitted = st.form_submit_button("➕ Add KPI", type="primary")

    if submitted:
        kpi_spec = {
            "name": kpi_name,
            "label": kpi_label,
            "formula": kpi_formula,
            "format": kpi_format,
            "description": kpi_description
        }

        result = spec_engine.add_kpi(selected_sheet, kpi_spec)

        if result.is_valid:
            st.success(f"✅ KPI '{kpi_label}' added!")
            st.session_state.workbook_spec = spec_engine.get_spec_dict()
            st.rerun()
        else:
            for error in result.errors:
                st.error(f"❌ {error}")

    # Show existing KPIs
    if ws.kpis:
        st.markdown("---")
        st.markdown("### Existing KPIs")
        for i, kpi in enumerate(ws.kpis):
            with st.expander(f"🎯 {kpi.get('label', 'KPI')} ({kpi.get('format', 'number')})"):
                col1, col2 = st.columns(2)
                with col1:
                    st.code(kpi.get('formula', ''), language="excel")
                    st.caption(kpi.get('description', ''))
                with col2:
                    st.markdown(f"**Name:** {kpi.get('name', '')}")
                    st.markdown(f"**Format:** {kpi.get('format', 'number')}")
                    if st.button(f"Remove", key=f"remove_kpi_{i}"):
                        # Note: No remove_kpi method yet, would need to implement
                        st.info("Remove functionality coming soon")


def render_ai_recommendations(spec, ai_engine, spec_engine, excel_engine, preview_engine):
    """Render AI-powered dashboard recommendations."""
    st.markdown("### 🤖 AI Dashboard Recommendations")
    st.markdown("Get AI suggestions for dashboards, charts, and KPIs based on your workbook structure.")

    if not ai_engine.is_available():
        st.error("🔴 AI Engine not available. Configure API key in Settings.")
        return

    # Prepare data sample
    data_sample = None
    if 'generated_workbook' in st.session_state and st.session_state.generated_workbook:
        preview_result = preview_engine.generate_workbook_preview(st.session_state.generated_workbook)
        data_sample = {}
        for sheet_name, ws_data in preview_result.get("worksheets", {}).items():
            data_sample[sheet_name] = {
                "columns": [h["name"] for h in ws_data.get("headers", [])],
                "sample_rows": ws_data.get("rows", [])[:5]
            }

    if st.button("🎯 Get AI Recommendations", type="primary"):
        with st.spinner("🤖 AI is analyzing your workbook..."):
            response = ai_engine.generate_dashboard_recommendations(
                workbook_spec=spec.model_dump(),
                data_sample=data_sample
            )

        if not response.success:
            st.error(f"❌ Failed to get recommendations: {response.error}")
            return

        recommendations = response.data.get("recommendations", [])

        if not recommendations:
            st.info("No specific recommendations generated.")
            return

        st.success(f"✅ Generated {len(recommendations)} recommendations!")

        for i, rec in enumerate(recommendations):
            with st.expander(f"{rec.get('type', '').title()}: {rec.get('title', f'Recommendation {i+1}')}"):
                col1, col2 = st.columns([2, 1])

                with col1:
                    st.markdown(f"**Target:** {rec.get('target_worksheet', 'N/A')}")
                    st.markdown(f"**Description:** {rec.get('description', '')}")
                    st.markdown(f"**Priority:** {rec.get('priority', 'Medium')}")

                    config = rec.get('config', {})
                    if config:
                        st.markdown("**Configuration:**")
                        st.json(config)

                with col2:
                    if st.button(f"Apply", key=f"apply_rec_{i}"):
                        apply_recommendation(rec, spec_engine, excel_engine, preview_engine)


def apply_recommendation(rec, spec_engine, excel_engine, preview_engine):
    """Apply an AI recommendation to the specification."""
    rec_type = rec.get('type')
    target = rec.get('target_worksheet')
    config = rec.get('config', {})

    try:
        if rec_type == 'dashboard':
            # Add dashboard worksheet
            from utils.validators import WorksheetSpec, ColumnSpec, DataType
            ws_spec = WorksheetSpec(
                name=config.get('name', 'Dashboard'),
                purpose=config.get('purpose', 'Dashboard'),
                columns=config.get('columns', []),
                kpis=config.get('kpis', []),
                charts=config.get('charts', []),
                tab_color="4472C4"
            )
            result = spec_engine.add_worksheet(ws_spec, position=0)

        elif rec_type == 'chart':
            result = spec_engine.add_chart(target, config)

        elif rec_type == 'kpi':
            result = spec_engine.add_kpi(target, config)

        elif rec_type == 'conditional_format':
            # Would need to add conditional formatting to column
            st.info("Conditional format application coming soon")
            return

        else:
            st.warning(f"Unknown recommendation type: {rec_type}")
            return

        if result.is_valid:
            st.success("✅ Recommendation applied!")
            st.session_state.workbook_spec = spec_engine.get_spec_dict()
            st.rerun()
        else:
            for error in result.errors:
                st.error(f"❌ {error}")

    except Exception as e:
        st.error(f"❌ Failed to apply recommendation: {str(e)}")