"""
Workbook Editor module for AI Excel Product Studio.
Upload and improve existing workbooks with AI-powered editing.
"""

import streamlit as st
import json
import io
from typing import Dict, Any, List, Optional
from datetime import datetime

from engines import (
    get_ai_engine, AIResponse,
    create_workbook_editor, WorkbookEditor,
    create_excel_engine, ExcelEngine,
    create_preview_engine, PreviewEngine,
    create_validation_engine, ValidationEngine
)
from config import get_config
from utils.validators import ValidationResult
from utils.helpers import get_timestamp_str
from utils.security import FileValidator, TempFileManager


def render():
    """Render the Upload & Improve Workbook page."""
    st.markdown("## 📁 Upload & Improve Workbook")
    st.markdown("Upload an existing Excel workbook and enhance it with AI-powered suggestions and modifications.")

    # Initialize engines
    ai_engine = get_ai_engine()
    workbook_editor = create_workbook_editor()
    excel_engine = create_excel_engine()
    preview_engine = create_preview_engine()
    validation_engine = create_validation_engine()

    # Check AI availability
    ai_available = ai_engine.is_available()

    # File uploader
    st.markdown("### Upload Excel File")
    uploaded_file = st.file_uploader(
        "Choose an Excel file (.xlsx, .xls, .xlsm)",
        type=["xlsx", "xls", "xlsm", "xltx"],
        help="Upload a workbook to analyze and improve",
        key="workbook_uploader"
    )

    if uploaded_file:
        # Validate file
        validator = FileValidator()
        valid, error = validator.validate_excel_file(uploaded_file)
        if not valid:
            st.error(error)
            return

        # Load workbook
        with st.spinner("📖 Loading workbook..."):
            file_bytes = uploaded_file.read()
            load_result = workbook_editor.load_workbook(file_bytes)

        if not load_result.is_valid:
            st.error(f"❌ Failed to load workbook: {load_result.errors[0] if load_result.errors else 'Unknown error'}")
            return

        # Store in session state
        st.session_state['editing_workbook_bytes'] = file_bytes
        st.session_state['editing_workbook_info'] = load_result.data

        # Display workbook info
        render_workbook_info(load_result.data)

        # Show preview
        preview_result = preview_engine.generate_workbook_preview(file_bytes)
        st.session_state['editing_workbook_previews'] = preview_result

        render_workbook_preview(preview_result)

        # AI Editing section (only if AI available)
        if ai_available:
            st.markdown("---")
            st.markdown("### 🤖 AI-Powered Editing")
            render_ai_editing_interface(workbook_editor, ai_engine, excel_engine, preview_engine, validation_engine)
        else:
            st.info("💡 Configure your Gemini API key in Settings to enable AI-powered editing features.")

        # Manual editing options
        st.markdown("---")
        st.markdown("### 🔧 Quick Actions")
        render_quick_actions(workbook_editor, excel_engine, preview_engine, validation_engine)


def render_workbook_info(info: Dict[str, Any]):
    """Display workbook information."""
    st.markdown("### 📋 Workbook Information")

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("Worksheets", info.get('sheet_count', 0))
    with col2:
        st.metric("Total Formulas", info.get('total_formulas', 0))
    with col3:
        st.metric("Total Charts", info.get('total_charts', 0))
    with col4:
        st.metric("Total Tables", info.get('total_tables', 0))

    # Worksheet details
    with st.expander("📄 Worksheet Details"):
        for ws in info.get('worksheets', []):
            st.markdown(f"**{ws['name']}** — {ws['max_row']} rows × {ws['max_column']} cols")
            if ws['tables']:
                st.caption(f"  Tables: {', '.join(ws['tables'])}")
            if ws['charts']:
                st.caption(f"  Charts: {ws['charts']} chart(s)")
            if ws['formulas']:
                st.caption(f"  Formulas: {ws['formulas']}")


def render_workbook_preview(previews: Dict[str, Any]):
    """Render workbook preview."""
    if not previews or "worksheets" not in previews:
        return

    st.markdown("### 👁️ Workbook Preview")

    sheet_names = list(previews["worksheets"].keys())
    selected_sheet = st.selectbox("Select worksheet", sheet_names, key="preview_sheet_select")

    if selected_sheet and selected_sheet in previews["worksheets"]:
        ws_data = previews["worksheets"][selected_sheet]

        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Rows", ws_data.get("max_row", 0))
        with col2:
            st.metric("Columns", ws_data.get("max_column", 0))
        with col3:
            st.metric("Charts", len(ws_data.get("charts", [])))
        with col4:
            st.metric("Tables", len(ws_data.get("tables", [])))

        # Data table
        if ws_data.get("rows"):
            headers = [h["name"] for h in ws_data.get("headers", [])]
            rows = ws_data.get("rows", [])
            display_rows = rows[:30]

            import pandas as pd
            df = pd.DataFrame(display_rows, columns=headers)
            st.dataframe(df, use_container_width=True, hide_index=True)

            if len(rows) > 30:
                st.caption(f"Showing 30 of {len(rows)} rows")

        # Charts
        if ws_data.get("charts"):
            st.markdown("**Charts:**")
            for chart in ws_data["charts"]:
                st.markdown(f"  • {chart.get('title', 'Chart')} ({chart.get('type', 'unknown')})")

        # Thumbnail
        if "thumbnails" in previews and selected_sheet in previews["thumbnails"]:
            thumb_b64 = previews["thumbnails"][selected_sheet]
            st.image(f"data:image/png;base64,{thumb_b64}", caption=f"{selected_sheet} preview")


def render_ai_editing_interface(
    workbook_editor: WorkbookEditor,
    ai_engine,
    excel_engine: ExcelEngine,
    preview_engine: PreviewEngine,
    validation_engine: ValidationEngine
):
    """Render AI editing chat interface."""
    st.markdown("Chat with AI to modify your workbook. Examples:")
    st.markdown("""
    - *"Change the theme to sage green"*
    - *"Add a monthly revenue chart to the Dashboard sheet"*
    - *"Add a low stock warning conditional format to the Inventory sheet"*
    - *"Create a summary dashboard with KPIs"*
    - *"Fix the net profit formula in the Financials sheet"*
    """)

    # Initialize chat history
    if 'editing_chat_history' not in st.session_state:
        st.session_state.editing_chat_history = []

    # Display chat history
    for msg in st.session_state.editing_chat_history:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    # Chat input
    user_input = st.chat_input("Describe the changes you want to make...")

    if user_input:
        # Add user message
        st.session_state.editing_chat_history.append({"role": "user", "content": user_input})

        with st.chat_message("assistant"):
            with st.spinner("🤖 AI is analyzing your request..."):
                # Get workbook info for context
                workbook_info = st.session_state.get('editing_workbook_info', {})

                # Generate editing plan
                ai_response: AIResponse = ai_engine.generate_editing_plan(
                    current_workbook_info=workbook_info,
                    user_request=user_input
                )

            if not ai_response.success:
                st.error(f"❌ Failed to generate editing plan: {ai_response.error}")
                st.session_state.editing_chat_history.append({"role": "assistant", "content": f"Error: {ai_response.error}"})
                st.rerun()

            # Parse editing plan
            plan_data = ai_response.data
            if isinstance(plan_data, dict) and "text" in plan_data:
                try:
                    plan = json.loads(plan_data["text"])
                except json.JSONDecodeError:
                    st.error("❌ Invalid editing plan format from AI")
                    st.rerun()
            else:
                plan = plan_data

            operations = plan.get("operations", [])
            summary = plan.get("summary", "Applying changes...")
            warnings = plan.get("warnings", [])

            # Show plan
            st.markdown(f"**Plan:** {summary}")
            if warnings:
                for w in warnings:
                    st.warning(f"⚠ {w}")

            if operations:
                st.markdown("**Operations:**")
                for op in operations:
                    st.markdown(f"  • **{op.get('operation', 'unknown')}** on {op.get('target', 'unknown')}: {op.get('reason', '')}")

                # Apply button
                if st.button("✅ Apply Changes", key="apply_edits"):
                    apply_edits(operations, workbook_editor, excel_engine, preview_engine, validation_engine)
            else:
                st.info("No operations needed.")


def apply_edits(
    operations: List[Dict[str, Any]],
    workbook_editor: WorkbookEditor,
    excel_engine: ExcelEngine,
    preview_engine: PreviewEngine,
    validation_engine: ValidationEngine
):
    """Apply editing operations to the workbook."""
    with st.spinner("🔧 Applying changes..."):
        result = workbook_editor.apply_editing_plan(operations)

    if not result.is_valid:
        st.error("❌ Some operations failed:")
        for error in result.errors:
            st.error(f"  • {error}")
        if result.warnings:
            for warning in result.warnings:
                st.warning(f"  ⚠ {warning}")
        return

    st.success("✅ Changes applied successfully!")

    # Get updated workbook
    updated_bytes = workbook_editor.get_workbook_bytes()

    # Validate
    val_result = validation_engine.validate_workbook_bytes(updated_bytes)

    # Update session state
    st.session_state['editing_workbook_bytes'] = updated_bytes
    st.session_state['editing_workbook_previews'] = preview_engine.generate_workbook_preview(updated_bytes)
    st.session_state['editing_workbook_info'] = workbook_editor.get_workbook_info()

    if val_result.errors:
        st.error("⚠️ Validation issues in updated workbook:")
        for error in val_result.errors:
            st.error(f"  • {error}")

    # Add to chat history
    st.session_state.editing_chat_history.append({
        "role": "assistant",
        "content": "Changes applied successfully! The workbook has been updated."
    })

    st.rerun()


def render_quick_actions(
    workbook_editor: WorkbookEditor,
    excel_engine: ExcelEngine,
    preview_engine: PreviewEngine,
    validation_engine: ValidationEngine
):
    """Render quick action buttons."""
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        if st.button("📥 Download Current", use_container_width=True):
            workbook_bytes = st.session_state.get('editing_workbook_bytes')
            if workbook_bytes:
                st.download_button(
                    "Download .xlsx",
                    data=workbook_bytes,
                    file_name="edited_workbook.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

    with col2:
        if st.button("🔄 Undo Changes", use_container_width=True):
            result = workbook_editor.undo_changes()
            if result.is_valid:
                st.success("✅ Changes undone")
                updated_bytes = workbook_editor.get_workbook_bytes()
                st.session_state['editing_workbook_bytes'] = updated_bytes
                st.session_state['editing_workbook_previews'] = preview_engine.generate_workbook_preview(updated_bytes)
                st.rerun()
            else:
                st.error(f"❌ Undo failed: {result.errors[0] if result.errors else 'Unknown error'}")

    with col3:
        if st.button("🎨 Generate Thumbnails", use_container_width=True):
            st.session_state.current_page = "Etsy Thumbnail Studio"
            st.rerun()

    with col4:
        if st.button("📄 Generate PDF Guide", use_container_width=True):
            st.session_state.current_page = "PDF Guide Generator"
            st.rerun()


def render_ai_editor():
    """Render the AI Workbook Editor page (alias for the editing interface)."""
    st.markdown("## ✏️ AI Workbook Editor")
    st.markdown("Chat with AI to modify your uploaded workbook.")

    # Check if workbook is loaded
    if 'editing_workbook_bytes' not in st.session_state:
        st.warning("⚠️ No workbook loaded. Please go to 'Upload & Improve Workbook' first.")
        if st.button("Go to Upload Page"):
            st.session_state.current_page = "Upload & Improve Workbook"
            st.rerun()
        return

    # Initialize engines
    ai_engine = get_ai_engine()
    workbook_editor = create_workbook_editor()
    excel_engine = create_excel_engine()
    preview_engine = create_preview_engine()
    validation_engine = create_validation_engine()

    # Reload workbook into editor
    workbook_bytes = st.session_state['editing_workbook_bytes']
    load_result = workbook_editor.load_workbook(workbook_bytes)

    if not load_result.is_valid:
        st.error("Failed to reload workbook")
        return

    # Show current workbook info
    render_workbook_info(load_result.data)

    # Render AI editing interface
    render_ai_editing_interface(workbook_editor, ai_engine, excel_engine, preview_engine, validation_engine)