"""
Settings module for AI Excel Product Studio.
Configuration for API keys, models, and application preferences.
"""

import streamlit as st
import os
from pathlib import Path

from config import get_config, SUPPORTED_GEMINI_MODELS, DESIGN_THEMES
from engines import get_ai_engine


def render():
    """Render the Settings page."""
    st.markdown("## ⚙️ Settings")
    st.markdown("Configure API keys, AI models, and application preferences.")

    # Initialize config
    config = get_config()

    # Tabs for different settings categories
    tab1, tab2, tab3, tab4 = st.tabs(["🔑 API Configuration", "🤖 AI Model", "🎨 Default Theme", "📁 File & Export"])

    with tab1:
        render_api_settings(config)

    with tab2:
        render_model_settings(config)

    with tab3:
        render_theme_settings(config)

    with tab4:
        render_file_settings(config)

    # Test connection
    st.markdown("---")
    render_connection_test()


def render_api_settings(config):
    """Render API key configuration."""
    st.markdown("### 🔑 Gemini API Key")

    # Current status
    if config.gemini_api_key:
        masked_key = config.gemini_api_key[:8] + "..." + config.gemini_api_key[-4:] if len(config.gemini_api_key) > 12 else "***"
        st.success(f"✅ API Key configured: {masked_key}")
    else:
        st.error("❌ No API key configured")

    st.markdown("""
    **How to get a Gemini API Key:**
    1. Go to [Google AI Studio](https://aistudio.google.com/apikey)
    2. Sign in with your Google account
    3. Click "Create API Key"
    4. Copy the key and paste it below
    """)

    # API key input
    new_api_key = st.text_input(
        "Gemini API Key",
        type="password",
        placeholder="Enter your API key here...",
        help="Your Google AI Studio API key",
        key="api_key_input"
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("💾 Save API Key", type="primary", use_container_width=True):
            if new_api_key:
                save_api_key(new_api_key)
            else:
                st.error("Please enter an API key")

    with col2:
        if st.button("🗑️ Clear API Key", use_container_width=True):
            clear_api_key()

    # Local development info
    with st.expander("💻 Local Development Setup"):
        st.markdown("""
        For local development, you can also set the API key as an environment variable:

        **Linux/Mac:**
        ```bash
        export GEMINI_API_KEY="your_api_key_here"
        streamlit run app.py
        ```

        **Windows (PowerShell):**
        ```powershell
        $env:GEMINI_API_KEY="your_api_key_here"
        streamlit run app.py
        ```

        **Windows (Command Prompt):**
        ```cmd
        set GEMINI_API_KEY=your_api_key_here
        streamlit run app.py
        ```

        **Or create a `.env` file in the project root:**
        ```
        GEMINI_API_KEY=your_api_key_here
        ```
        """)

    # Streamlit Cloud deployment info
    with st.expander("☁️ Streamlit Community Cloud Deployment"):
        st.markdown("""
        When deploying to Streamlit Community Cloud:
        1. Go to your app settings
        2. Click "Secrets"
        3. Add your API key in TOML format:
        ```toml
        GEMINI_API_KEY = "your_actual_api_key_here"
        GEMINI_MODEL = "gemini-2.0-flash-exp"
        ```
        4. Save and redeploy
        """)


def render_model_settings(config):
    """Render AI model configuration."""
    st.markdown("### 🤖 AI Model Settings")

    # Current model
    st.info(f"Current model: **{config.gemini_model}**")

    # Model selection
    selected_model = st.selectbox(
        "Gemini Model",
        options=SUPPORTED_GEMINI_MODELS,
        index=SUPPORTED_GEMINI_MODELS.index(config.gemini_model) if config.gemini_model in SUPPORTED_GEMINI_MODELS else 0,
        help="Select the Gemini model to use for AI generation"
    )

    # Model info
    model_info = {
        "gemini-2.0-flash-exp": "Latest experimental model with improved reasoning and speed",
        "gemini-1.5-pro": "High-capability model for complex tasks",
        "gemini-1.5-flash": "Fast, efficient model for high-volume tasks",
        "gemini-1.0-pro": "Legacy stable model",
    }

    st.caption(model_info.get(selected_model, ""))

    # Advanced settings
    with st.expander("⚙️ Advanced Settings"):
        timeout = st.number_input(
            "Request Timeout (seconds)",
            min_value=10,
            max_value=300,
            value=config.gemini_timeout,
            help="Maximum time to wait for API response"
        )

        max_retries = st.number_input(
            "Max Retries",
            min_value=1,
            max_value=10,
            value=config.gemini_max_retries,
            help="Number of retry attempts for failed requests"
        )

    if st.button("💾 Save Model Settings", type="primary", use_container_width=True):
        save_model_settings(selected_model, timeout, max_retries)


def render_theme_settings(config):
    """Render default theme configuration."""
    st.markdown("### 🎨 Default Design Theme")

    current_theme = getattr(config, 'default_theme', 'Modern Professional')
    selected_theme = st.selectbox(
        "Default Theme for New Workbooks",
        options=list(DESIGN_THEMES.keys()),
        index=list(DESIGN_THEMES.keys()).index(current_theme) if current_theme in DESIGN_THEMES else 0
    )

    # Preview theme colors
    theme = DESIGN_THEMES[selected_theme]
    st.markdown("**Color Preview:**")
    cols = st.columns(5)
    colors_to_show = [
        ("Primary", theme.get("primary")),
        ("Secondary", theme.get("secondary")),
        ("Accent", theme.get("accent")),
        ("Background", theme.get("background")),
        ("Text", theme.get("text")),
    ]

    for col, (label, color) in zip(cols, colors_to_show):
        with col:
            st.markdown(f"""
            <div style="
                background: {color};
                color: {'white' if label in ['Primary', 'Secondary', 'Accent', 'Text'] else 'black'};
                padding: 1rem;
                border-radius: 8px;
                text-align: center;
                font-size: 0.875rem;
            ">
                {label}<br><code>{color}</code>
            </div>
            """, unsafe_allow_html=True)

    if st.button("💾 Save Theme Preference", type="primary", use_container_width=True):
        save_theme_preference(selected_theme)


def render_file_settings(config):
    """Render file and export settings."""
    st.markdown("### 📁 File & Export Settings")

    col1, col2 = st.columns(2)

    with col1:
        max_upload = st.number_input(
            "Max Upload Size (MB)",
            min_value=5,
            max_value=200,
            value=config.max_upload_size_mb,
            help="Maximum file size for uploads"
        )

        enable_video = st.checkbox(
            "Enable Video Generation",
            value=config.enable_video_generation,
            help="Enable video tutorial generation (requires FFmpeg)"
        )

    with col2:
        enable_libreoffice = st.checkbox(
            "Enable LibreOffice Recalculation",
            value=config.enable_libreoffice_recalc,
            help="Use LibreOffice to recalculate formulas (if available)"
        )

        debug_mode = st.checkbox(
            "Debug Mode",
            value=config.debug_mode,
            help="Enable debug logging and verbose output"
        )

    # Export defaults
    st.markdown("#### Export Defaults")
    default_zip_name = st.text_input(
        "Default Package Name",
        value=config.export_zip_name,
        help="Base name for exported ZIP packages"
    )

    if st.button("💾 Save File Settings", type="primary", use_container_width=True):
        save_file_settings(max_upload, enable_video, enable_libreoffice, debug_mode, default_zip_name)


def render_connection_test():
    """Render AI connection test."""
    st.markdown("### 🔌 Connection Test")

    ai_engine = get_ai_engine()

    if st.button("🔍 Test AI Connection", use_container_width=True):
        if not ai_engine.is_available():
            st.error("❌ AI Engine not initialized. Check API key configuration.")
            return

        with st.spinner("Testing connection..."):
            result = ai_engine.test_connection()

        if result.success:
            st.success("✅ Connection successful!")
            if result.data:
                st.json(result.data)
        else:
            st.error(f"❌ Connection failed: {result.error}")


def save_api_key(api_key: str):
    """Save API key to environment/streamlit secrets."""
    # For Streamlit Cloud, this would need to be in secrets.toml
    # For local, we can set environment variable for current session
    os.environ["GEMINI_API_KEY"] = api_key
    st.success("✅ API key saved for this session!")
    st.info("💡 For permanent storage, add to `.streamlit/secrets.toml` or environment variables.")
    st.rerun()


def clear_api_key():
    """Clear API key."""
    if "GEMINI_API_KEY" in os.environ:
        del os.environ["GEMINI_API_KEY"]
    st.success("✅ API key cleared!")
    st.rerun()


def save_model_settings(model: str, timeout: int, max_retries: int):
    """Save model settings."""
    os.environ["GEMINI_MODEL"] = model
    os.environ["GEMINI_TIMEOUT"] = str(timeout)
    os.environ["GEMINI_MAX_RETRIES"] = str(max_retries)
    st.success("✅ Model settings saved for this session!")
    st.rerun()


def save_theme_preference(theme: str):
    """Save theme preference."""
    # Store in session state for current session
    st.session_state['default_theme'] = theme
    st.success(f"✅ Default theme set to {theme}!")
    st.rerun()


def save_file_settings(max_upload: int, enable_video: bool, enable_libreoffice: bool, debug_mode: bool, default_zip_name: str):
    """Save file settings."""
    os.environ["MAX_UPLOAD_SIZE_MB"] = str(max_upload)
    os.environ["ENABLE_VIDEO_GENERATION"] = str(enable_video).lower()
    os.environ["ENABLE_LIBREOFFICE_RECALC"] = str(enable_libreoffice).lower()
    os.environ["DEBUG_MODE"] = str(debug_mode).lower()
    st.success("✅ File settings saved for this session!")
    st.rerun()


# Import os at module level
import os