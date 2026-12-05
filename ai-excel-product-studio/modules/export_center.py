"""
Product Export Center module for AI Excel Product Studio.
Package all generated files into a complete digital product ZIP.
"""

import streamlit as st
import base64
import json
from typing import Dict, Any, List, Optional
from datetime import datetime

from engines import (
    create_export_engine, ExportEngine,
    create_preview_engine, PreviewEngine
)
from config import get_config
from utils.helpers import get_timestamp_str, get_file_size_str


def render():
    """Render the Product Export Center page."""
    st.markdown("## 📦 Product Export Center")
    st.markdown("Package your workbook, guides, images, and videos into a complete digital product for sale.")

    # Initialize engines
    export_engine = create_export_engine()
    preview_engine = create_preview_engine()

    # Check what we have available
    has_workbook = 'generated_workbook' in st.session_state and st.session_state.generated_workbook
    has_spec = 'workbook_spec' in st.session_state and st.session_state.workbook_spec
    has_images = 'listing_images' in st.session_state and st.session_state.listing_images
    has_video = 'tutorial_video' in st.session_state and st.session_state.tutorial_video
    has_pdf = 'pdf_guide' in st.session_state and st.session_state.pdf_guide

    # Status overview
    st.markdown("### 📋 Package Contents Status")

    col1, col2, col3, col4, col5 = st.columns(5)
    with col1:
        status = "✅" if has_workbook else "❌"
        st.metric("Workbook", status, help="Main Excel file")
    with col2:
        status = "✅" if has_pdf else "❌"
        st.metric("PDF Guides", status, help="User guide & setup instructions")
    with col3:
        count = len(st.session_state.listing_images) if has_images else 0
        status = f"✅ ({count})" if has_images else "❌"
        st.metric("Listing Images", status, help="Etsy marketing images")
    with col4:
        status = "✅" if has_video and st.session_state.tutorial_video.get('video_base64') else ("📄" if has_video else "❌")
        st.metric("Video", status, help="Tutorial video")
    with col5:
        status = "✅" if has_spec else "❌"
        st.metric("Specification", status, help="Workbook specification")

    # Missing items warning
    missing = []
    if not has_workbook:
        missing.append("Workbook")
    if not has_pdf:
        missing.append("PDF Guides")
    if not has_images:
        missing.append("Listing Images")
    if not has_video:
        missing.append("Tutorial Video")

    if missing:
        st.warning(f"⚠️ Missing: {', '.join(missing)}. Generate them in their respective modules before exporting.")

    # Package configuration
    st.markdown("---")
    st.markdown("### ⚙️ Package Configuration")

    col1, col2 = st.columns(2)

    with col1:
        product_name = st.text_input(
            "Product Name",
            value=st.session_state.workbook_spec.get('title', 'AI Excel Product') if has_spec else 'AI Excel Product'
        )

        brand_name = st.text_input(
            "Brand Name",
            value="AI Excel Product Studio"
        )

        version = st.text_input("Version", value="1.0.0")

    with col2:
        # Select what to include
        st.markdown("**Include in Package:**")
        include_workbook = st.checkbox("Excel Workbook (.xlsx)", value=has_workbook, disabled=not has_workbook)
        include_user_guide = st.checkbox("User Guide (PDF)", value=has_pdf, disabled=not has_pdf)
        include_setup = st.checkbox("Setup Instructions (PDF)", value=has_pdf, disabled=not has_pdf)
        include_images = st.checkbox("Listing Images (PNG)", value=has_images, disabled=not has_images)
        include_video = st.checkbox("Tutorial Video (MP4)", value=has_video and st.session_state.tutorial_video.get('video_base64') is not None,
                                     disabled=not (has_video and st.session_state.tutorial_video.get('video_base64')))
        include_script = st.checkbox("Video Script (PDF)", value=has_video, disabled=not has_video)

    # Generate package button
    if has_workbook:
        if st.button("📦 Create Complete Package", type="primary", use_container_width=True):
            create_package(
                include_workbook, include_user_guide, include_setup,
                include_images, include_video, include_script,
                product_name, brand_name, version,
                export_engine
            )
    else:
        st.error("❌ Cannot create package without a workbook. Generate a workbook first.")

    # Display package results
    if 'export_package' in st.session_state and st.session_state.export_package:
        package = st.session_state.export_package

        st.markdown("---")
        st.markdown("### 📦 Package Created Successfully!")

        manifest = package.get('manifest', {})
        files = package.get('files', [])

        # Summary metrics
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Total Files", manifest.get('file_count', 0))
        with col2:
            st.metric("Total Size", get_file_size_str(manifest.get('total_size', 0)))
        with col3:
            st.metric("Package Name", manifest.get('product_name', 'Product'))

        # File list
        with st.expander("📁 Package Contents", expanded=True):
            for f in files:
                col1, col2 = st.columns([3, 1])
                with col1:
                    st.markdown(f"  📄 **{f['path']}** — {f['description']}")
                with col2:
                    st.caption(f["size_str"])

        # Download buttons
        st.markdown("---")
        st.markdown("### 📥 Download Options")

        col1, col2 = st.columns(2)

        with col1:
            if package.get('zip_bytes'):
                st.download_button(
                    "📦 Download Complete Package (ZIP)",
                    data=package['zip_bytes'],
                    file_name=f"{product_name.replace(' ', '_')}_Package.zip",
                    mime="application/zip",
                    use_container_width=True
                )

        with col2:
            # Individual files
            if st.button("📁 Show Individual Downloads", use_container_width=True):
                show_individual_downloads(package)


def create_package(
    include_workbook: bool,
    include_user_guide: bool,
    include_setup: bool,
    include_images: bool,
    include_video: bool,
    include_script: bool,
    product_name: str,
    brand_name: str,
    version: str,
    export_engine: ExportEngine
):
    """Create the digital product package."""
    with st.spinner("📦 Building package..."):
        # Prepare data
        workbook_bytes = st.session_state.generated_workbook if include_workbook else None
        workbook_spec = st.session_state.workbook_spec if hasattr(st.session_state, 'workbook_spec') else {}

        pdf_guide_bytes = None
        setup_instructions_bytes = None
        if include_user_guide and 'pdf_guide' in st.session_state:
            pdf_guide_bytes = st.session_state.pdf_guide.get('user_guide')
        if include_setup and 'pdf_guide' in st.session_state:
            setup_instructions_bytes = st.session_state.pdf_guide.get('setup_instructions')

        listing_images = st.session_state.listing_images if include_images else None

        video_bytes = None
        video_script = None
        if include_video and 'tutorial_video' in st.session_state:
            tv = st.session_state.tutorial_video
            if tv.get('video_base64'):
                video_bytes = base64.b64decode(tv['video_base64'])
            if include_script and tv.get('script'):
                video_script = tv['script']

        # Create package
        result = export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=workbook_spec,
            pdf_guide_bytes=pdf_guide_bytes,
            setup_instructions_bytes=setup_instructions_bytes,
            listing_images=listing_images,
            video_bytes=video_bytes,
            video_script=video_script,
        )

    if not result.get('success'):
        st.error(f"❌ Package creation failed: {result.get('error', 'Unknown error')}")
        return

    # Store in session state
    st.session_state.export_package = result
    st.success("✅ Package created successfully!")
    st.rerun()


def show_individual_downloads(package: Dict[str, Any]):
    """Show individual file downloads."""
    st.markdown("### 📁 Individual File Downloads")

    downloads = package.get('individual_downloads', {})
    if not downloads:
        # Extract from zip
        from engines.export_engine import ExportEngine
        export_engine = ExportEngine()
        downloads = export_engine.create_individual_downloads(package)
        package['individual_downloads'] = downloads

    for name, data in downloads.items():
        col1, col2 = st.columns([3, 1])
        with col1:
            st.markdown(f"  📄 **{name}**")
        with col2:
            st.download_button(
                "⬇️",
                data=data,
                file_name=name.split('/')[-1],
                key=f"indiv_{name}",
                help=f"Download {name}"
            )


# Import base64
import base64