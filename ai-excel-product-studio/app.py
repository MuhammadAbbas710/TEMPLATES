"""
AI Excel Product Studio - Main Application Entry Point
A professional AI-powered platform for creating Excel digital products.
"""

import streamlit as st
import os
import sys
from pathlib import Path

# Add project root to path
project_root = Path(__file__).parent
sys.path.insert(0, str(project_root))

# Page configuration
st.set_page_config(
    page_title="AI Excel Product Studio",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        'Get Help': 'https://github.com/your-repo/ai-excel-product-studio',
        'Report a bug': 'https://github.com/your-repo/ai-excel-product-studio/issues',
        'About': "AI Excel Product Studio v1.0.0 - Professional AI-powered Excel product creation platform"
    }
)

# ===== ADDED: get_ai_engine() function to fix import error =====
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
# ===== END FIX =====

# Load custom CSS
def load_css():
    """Load custom CSS for premium styling."""
    st.markdown("""
    <style>
    /* Main theme colors */
    :root {
        --primary: #1e3a5f;
        --secondary: #2c5f8a;
        --accent: #00a86b;
        --background: #f8fafc;
        --surface: #ffffff;
        --text: #1e293b;
        --text-secondary: #64748b;
        --border: #e2e8f0;
        --success: #059669;
        --warning: #d97706;
        --error: #dc2626;
    }

    /* Global styles */
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
        max-width: 1400px;
    }

    /* Header styles */
    .app-header {
        background: linear-gradient(135deg, var(--primary) 0%, var(--secondary) 100%);
        color: white;
        padding: 1.5rem 2rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        box-shadow: 0 4px 20px rgba(30, 58, 95, 0.15);
    }

    .app-header h1 {
        margin: 0;
        font-size: 1.75rem;
        font-weight: 700;
        display: flex;
        align-items: center;
        gap: 0.75rem;
    }

    .app-header p {
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
        font-size: 1rem;
    }

    /* Card styles */
    .metric-card {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 12px;
        padding: 1.5rem;
        transition: all 0.2s ease;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.04);
    }

    .metric-card:hover {
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.08);
        border-color: var(--accent);
    }

    .metric-card h3 {
        margin: 0 0 0.5rem 0;
        font-size: 0.875rem;
        font-weight: 600;
        color: var(--text-secondary);
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }

    .metric-card .value {
        font-size: 2rem;
        font-weight: 700;
        color: var(--text);
        margin: 0;
    }

    .metric-card .icon {
        font-size: 2.5rem;
        margin-bottom: 0.5rem;
        display: block;
    }

    /* Module cards */
    .module-card {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 12px;
        padding: 1.5rem;
        height: 100%;
        transition: all 0.2s ease;
        cursor: pointer;
    }

    .module-card:hover {
        border-color: var(--accent);
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.08);
        transform: translateY(-2px);
    }

    .module-card h4 {
        margin: 0 0 0.5rem 0;
        font-size: 1.1rem;
        font-weight: 600;
        color: var(--text);
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    .module-card p {
        margin: 0;
        font-size: 0.9rem;
        color: var(--text-secondary);
        line-height: 1.5;
    }

    .module-card .badge {
        display: inline-block;
        background: var(--accent);
        color: white;
        padding: 0.25rem 0.75rem;
        border-radius: 9999px;
        font-size: 0.7rem;
        font-weight: 600;
        margin-top: 0.75rem;
    }

    /* Sidebar styles */
    .sidebar-nav {
        padding: 1rem 0;
    }

    .sidebar-nav .nav-item {
        display: flex;
        align-items: center;
        gap: 0.75rem;
        padding: 0.75rem 1rem;
        border-radius: 8px;
        margin: 0.25rem 0.5rem;
        color: var(--text-secondary);
        text-decoration: none;
        transition: all 0.15s ease;
        font-weight: 500;
    }

    .sidebar-nav .nav-item:hover,
    .sidebar-nav .nav-item.active {
        background: var(--primary);
        color: white;
    }

    .sidebar-nav .nav-item.active {
        font-weight: 600;
    }

    /* Status indicators */
    .status-indicator {
        display: inline-flex;
        align-items: center;
        gap: 0.5rem;
        padding: 0.5rem 1rem;
        border-radius: 9999px;
        font-size: 0.875rem;
        font-weight: 500;
    }

    .status-connected {
        background: rgba(5, 150, 105, 0.1);
        color: var(--success);
    }

    .status-disconnected {
        background: rgba(220, 38, 38, 0.1);
        color: var(--error);
    }

    /* Progress bars */
    .stProgress > div > div > div > div {
        background: linear-gradient(90deg, var(--primary), var(--accent));
    }

    /* Buttons */
    .stButton > button {
        border-radius: 8px;
        font-weight: 600;
        padding: 0.625rem 1.5rem;
        transition: all 0.15s ease;
    }

    .stButton > button[kind="primary"] {
        background: var(--primary);
        border: none;
    }

    .stButton > button[kind="primary"]:hover {
        background: var(--secondary);
    }

    .stButton > button[kind="secondary"] {
        background: var(--surface);
        border: 1px solid var(--border);
        color: var(--text);
    }

    .stButton > button[kind="secondary"]:hover {
        border-color: var(--accent);
        color: var(--accent);
    }

    /* File uploader */
    .stFileUploader > div > div {
        border: 2px dashed var(--border);
        border-radius: 12px;
        padding: 2rem;
        transition: all 0.15s ease;
    }

    .stFileUploader > div > div:hover {
        border-color: var(--accent);
        background: rgba(0, 168, 107, 0.05);
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.5rem;
        background: transparent;
    }

    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 0.75rem 1.5rem;
        font-weight: 500;
        color: var(--text-secondary);
        background: transparent;
        border: 1px solid transparent;
    }

    .stTabs [data-baseweb="tab"]:hover {
        color: var(--text);
        background: var(--background);
    }

    .stTabs [aria-selected="true"] {
        color: var(--primary) !important;
        background: rgba(30, 58, 95, 0.1) !important;
        border-color: var(--primary) !important;
    }

    /* Expander */
    .streamlit-expanderHeader {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 8px;
        font-weight: 600;
        color: var(--text);
    }

    .streamlit-expanderContent {
        border: 1px solid var(--border);
        border-top: none;
        border-radius: 0 0 8px 8px;
        background: var(--surface);
    }

    /* Alert/Info boxes */
    .alert-success {
        background: rgba(5, 150, 105, 0.1);
        border: 1px solid var(--success);
        border-radius: 8px;
        padding: 1rem;
        color: var(--success);
    }

    .alert-warning {
        background: rgba(217, 119, 6, 0.1);
        border: 1px solid var(--warning);
        border-radius: 8px;
        padding: 1rem;
        color: var(--warning);
    }

    .alert-error {
        background: rgba(220, 38, 38, 0.1);
        border: 1px solid var(--error);
        border-radius: 8px;
        padding: 1rem;
        color: var(--error);
    }

    .alert-info {
        background: rgba(30, 58, 95, 0.1);
        border: 1px solid var(--primary);
        border-radius: 8px;
        padding: 1rem;
        color: var(--primary);
    }

    /* Code blocks */
    .stCodeBlock {
        border-radius: 8px !important;
        border: 1px solid var(--border) !important;
    }

    /* Dataframes */
    .stDataFrame {
        border: 1px solid var(--border);
        border-radius: 8px;
        overflow: hidden;
    }

    /* Hide streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}

    /* Custom scrollbar */
    ::-webkit-scrollbar {
        width: 8px;
        height: 8px;
    }

    ::-webkit-scrollbar-track {
        background: var(--background);
    }

    ::-webkit-scrollbar-thumb {
        background: var(--border);
        border-radius: 4px;
    }

    ::-webkit-scrollbar-thumb:hover {
        background: var(--text-secondary);
    }
    </style>
    """, unsafe_allow_html=True)


# Initialize session state
def init_session_state():
    """Initialize session state variables."""
    defaults = {
        'current_page': 'Home Dashboard',
        'workbook_spec': None,
        'generated_workbook': None,
        'workbook_previews': {},
        'listing_images': {},
        'tutorial_video': None,
        'pdf_guide': None,
        'export_package': None,
        'session_stats': {
            'workbooks_created': 0,
            'images_generated': 0,
            'videos_generated': 0,
            'projects': []
        },
        'ai_engine_status': None,
        'last_error': None,
    }

    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def render_header():
    """Render the application header."""
    st.markdown("""
    <div class="app-header">
        <h1>📊 AI Excel Product Studio</h1>
        <p>Create professional Excel digital products with AI-powered automation</p>
    </div>
    """, unsafe_allow_html=True)


def render_sidebar():
    """Render the sidebar navigation."""
    with st.sidebar:
        st.markdown('<div class="sidebar-nav">', unsafe_allow_html=True)

        # App status
        ai_engine = get_ai_engine()
        is_connected = ai_engine.is_available()

        status_class = "status-connected" if is_connected else "status-disconnected"
        status_text = "AI Connected" if is_connected else "AI Disconnected"

        st.markdown(f"""
        <div style="padding: 1rem; margin-bottom: 1rem; background: var(--surface); border: 1px solid var(--border); border-radius: 8px;">
            <div class="status-indicator {status_class}">
                {'🟢' if is_connected else '🔴'} {status_text}
            </div>
            <small style="color: var(--text-secondary);">Model: {ai_engine.config.gemini_model if is_connected else 'Not configured'}</small>
        </div>
        """, unsafe_allow_html=True)

        # Navigation items
        nav_items = [
            ("🏠", "Home Dashboard"),
            ("✨", "AI Spreadsheet Creator"),
            ("🖼️", "Reference Image Builder"),
            ("📁", "Upload & Improve Workbook"),
            ("✏️", "AI Workbook Editor"),
            ("📈", "Dashboard & Chart Studio"),
            ("🎨", "Etsy Thumbnail Studio"),
            ("🎬", "Instructional Video Studio"),
            ("📄", "PDF Guide Generator"),
            ("📦", "Product Export Center"),
            ("⚙️", "Settings"),
        ]

        current_page = st.session_state.get('current_page', 'Home Dashboard')

        for icon, label in nav_items:
            is_active = label == current_page
            active_class = "active" if is_active else ""

            if st.button(f"{icon}  {label}", key=f"nav_{label}", use_container_width=True,
                         type="primary" if is_active else "secondary"):
                st.session_state.current_page = label
                st.rerun()

        st.markdown('</div>', unsafe_allow_html=True)

        # Quick stats
        st.markdown("---")
        stats = st.session_state.session_stats
        st.markdown("### 📈 Session Stats")

        col1, col2 = st.columns(2)
        with col1:
            st.metric("Workbooks", stats['workbooks_created'])
            st.metric("Videos", stats['videos_generated'])
        with col2:
            st.metric("Images", stats['images_generated'])
            st.metric("Projects", len(stats['projects']))

        # API Key status
        st.markdown("---")
        config = get_config()
        if not config.gemini_api_key:
            st.warning("⚠️ No API key configured. Go to Settings to add your Gemini API key.")
        else:
            st.success("✅ API key configured")


def render_home_dashboard():
    """Render the home dashboard."""
    render_header()

    # Welcome section
    st.markdown("## Welcome to AI Excel Product Studio")
    st.markdown("""
    Transform your ideas into professional Excel digital products with AI-powered automation.
    Create workbooks, generate marketing materials, and package complete digital products for sale.
    """)

    # Quick action cards
    st.markdown("### Quick Actions")
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        if st.button("🚀 Create New Workbook", use_container_width=True, type="primary"):
            st.session_state.current_page = "AI Spreadsheet Creator"
            st.rerun()

    with col2:
        if st.button("🖼️ Build from Image", use_container_width=True):
            st.session_state.current_page = "Reference Image Builder"
            st.rerun()

    with col3:
        if st.button("📁 Improve Existing", use_container_width=True):
            st.session_state.current_page = "Upload & Improve Workbook"
            st.rerun()

    with col4:
        if st.button("📦 Export Package", use_container_width=True):
            st.session_state.current_page = "Product Export Center"
            st.rerun()

    st.markdown("---")

    # Module overview
    st.markdown("### Available Modules")

    modules = [
        ("✨ AI Spreadsheet Creator", "Generate complete workbooks from text prompts with formulas, charts, and formatting"),
        ("🖼️ Reference Image Builder", "Analyze spreadsheet screenshots and recreate functionality with AI vision"),
        ("📁 Upload & Improve Workbook", "Upload existing Excel files and enhance them with AI suggestions"),
        ("✏️ AI Workbook Editor", "Chat-based editing for existing workbooks - add sheets, formulas, charts"),
        ("📈 Dashboard & Chart Studio", "Create interactive dashboards with KPIs, charts, and visualizations"),
        ("🎨 Etsy Thumbnail Studio", "Generate professional marketing images for product listings"),
        ("🎬 Instructional Video Studio", "Create tutorial videos with narration and screen demonstrations"),
        ("📄 PDF Guide Generator", "Automatic user manuals with screenshots and instructions"),
        ("📦 Product Export Center", "Package everything into a complete digital product ZIP"),
    ]

    for i in range(0, len(modules), 3):
        cols = st.columns(3)
        for j, (title, desc) in enumerate(modules[i:i+3]):
            with cols[j]:
                st.markdown(f"""
                <div class="module-card">
                    <h4>{title}</h4>
                    <p>{desc}</p>
                    <span class="badge">Click to open</span>
                </div>
                """, unsafe_allow_html=True)

    st.markdown("---")

    # Recent projects
    projects = st.session_state.session_stats.get('projects', [])
    if projects:
        st.markdown("### Recent Projects")
        for project in projects[-5:]:
            with st.expander(f"📄 {project.get('name', 'Untitled')} - {project.get('date', 'Unknown date')}"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.write(f"Sheets: {project.get('sheets', 0)}")
                with col2:
                    st.write(f"Charts: {project.get('charts', 0)}")
                with col3:
                    st.write(f"Size: {project.get('size', 'Unknown')}")

                if st.button("Open Project", key=f"open_{project.get('id', '')}"):
                    # Load project logic here
                    pass
    else:
        st.info("No projects yet. Create your first workbook to get started!")


def render_page(page_name: str):
    """Render the appropriate page based on selection."""
    page_map = {
        "Home Dashboard": render_home_dashboard,
        "AI Spreadsheet Creator": render_create_workbook,
        "Reference Image Builder": render_reference_builder,
        "Upload & Improve Workbook": render_workbook_editor,
        "AI Workbook Editor": render_ai_workbook_editor,
        "Dashboard & Chart Studio": render_dashboard_studio,
        "Etsy Thumbnail Studio": render_thumbnail_studio,
        "Instructional Video Studio": render_video_studio,
        "PDF Guide Generator": render_pdf_generator,
        "Product Export Center": render_export_center,
        "Settings": render_settings,
    }

    renderer = page_map.get(page_name)
    if renderer:
        renderer()
    else:
        st.error(f"Page '{page_name}' not implemented yet")


# Import page renderers
def render_create_workbook():
    from modules.create_workbook import render as render_module
    render_module()


def render_reference_builder():
    from modules.reference_builder import render as render_module
    render_module()


def render_workbook_editor():
    from modules.workbook_editor import render as render_module
    render_module()


def render_ai_workbook_editor():
    from modules.workbook_editor import render_ai_editor
    render_ai_editor()


def render_dashboard_studio():
    from modules.dashboard_studio import render as render_module
    render_module()


def render_thumbnail_studio():
    from modules.thumbnail_studio import render as render_module
    render_module()


def render_video_studio():
    from modules.video_studio import render as render_module
    render_module()


def render_pdf_generator():
    from modules.pdf_generator import render as render_module
    render_module()


def render_export_center():
    from modules.export_center import render as render_module
    render_module()


def render_settings():
    from modules.settings import render as render_module
    render_module()


def get_config():
    """Get configuration from environment."""
    class Config:
        gemini_api_key = os.environ.get("GEMINI_API_KEY")
        gemini_model = os.environ.get("GEMINI_MODEL", "gemini-2.0-flash-exp")
    return Config()


# Main application
def main():
    """Main application entry point."""
    load_css()
    init_session_state()

    # Get current page
    current_page = st.session_state.get('current_page', 'Home Dashboard')

    # Render sidebar
    render_sidebar()

    # Render main content
    render_page(current_page)

    # Footer
    st.markdown("---")
    st.markdown(
        "<div style='text-align: center; color: var(--text-secondary); font-size: 0.875rem;'>"
        "AI Excel Product Studio v1.0.0 | Built with Streamlit & Google Gemini"
        "</div>",
        unsafe_allow_html=True
    )


if __name__ == "__main__":
    main()
