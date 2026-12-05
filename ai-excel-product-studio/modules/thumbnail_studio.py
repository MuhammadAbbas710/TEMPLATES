"""
Etsy Thumbnail Studio module for AI Excel Product Studio.
Generate professional marketing images for product listings.
"""

import streamlit as st
import base64
import io
from typing import Dict, Any, List, Optional
from datetime import datetime

from engines import (
    create_image_engine, ImageEngine,
    create_preview_engine, PreviewEngine
)
from config import get_config, DESIGN_THEMES, DEFAULT_THEME
from utils.helpers import get_timestamp_str, image_to_base64


def render():
    """Render the Etsy Thumbnail Studio page."""
    st.markdown("## 🎨 Etsy Thumbnail Studio")
    st.markdown("Generate professional marketing images for your Etsy product listings.")

    # Initialize engines
    image_engine = create_image_engine()
    preview_engine = create_preview_engine()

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

    # Load workbook data for image generation
    workbook_data = st.session_state.workbook_spec

    # Get workbook previews for thumbnails
    workbook_previews = {}
    if 'generated_workbook' in st.session_state and st.session_state.generated_workbook:
        workbook_previews = preview_engine.generate_workbook_preview(st.session_state.generated_workbook)
        # Store thumbnails in workbook_data for image engine
        if 'thumbnails' in workbook_previews:
            workbook_data['worksheet_thumbnails'] = workbook_previews['thumbnails']

    # Configuration
    st.markdown("### 🎨 Brand & Style Settings")
    col1, col2 = st.columns(2)

    with col1:
        brand_name = st.text_input("Brand Name", value="AI Excel Product Studio")
        product_title = st.text_input("Product Title", value=workbook_data.get('title', 'Excel Product'))
        subtitle = st.text_area("Subtitle", value=workbook_data.get('description', ''), height=80)

        design_theme = st.selectbox(
            "Design Theme",
            options=list(DESIGN_THEMES.keys()),
            index=list(DESIGN_THEMES.keys()).index(workbook_data.get('design_theme', DEFAULT_THEME))
        )

    with col2:
        st.markdown("#### Image Sizes")
        size_preset = st.selectbox(
            "Preset",
            ["Etsy Standard (2000×1500)", "Etsy Square (2000×2000)", "Social Media (1200×628)", "Custom"]
        )

        if size_preset == "Custom":
            custom_width = st.number_input("Width", min_value=400, max_value=4000, value=2000)
            custom_height = st.number_input("Height", min_value=300, max_value=4000, value=1500)
        else:
            sizes = {
                "Etsy Standard (2000×1500)": (2000, 1500),
                "Etsy Square (2000×2000)": (2000, 2000),
                "Social Media (1200×628)": (1200, 628),
            }
            custom_width, custom_height = sizes[size_preset]
            st.info(f"Size: {custom_width} × {custom_height} px")

        mockup_style = st.selectbox(
            "Mockup Style",
            ["laptop", "tablet", "frame", "none"],
            help="How to display the workbook in mockup images"
        )

        background_style = st.selectbox(
            "Background Style",
            ["solid", "gradient", "pattern"],
            help="Background style for images"
        )

    # Image types to generate
    st.markdown("### 📸 Select Images to Generate")
    image_types = [
        ("Main Cover", "Main_Thumbnail", "Primary product listing image with title and key features"),
        ("Dashboard Preview", "Dashboard_Preview", "Show the dashboard with KPIs and charts"),
        ("Worksheets Preview", "Worksheets_Preview", "Show worksheet tabs and sample data"),
        ("Features & Benefits", "Features_Benefits", "Highlight key features with icons"),
        ("What's Included", "Whats_Included", "List all files included in the package"),
        ("Compatibility", "Compatibility", "Show supported platforms"),
        ("How It Works", "How_It_Works", "Step-by-step usage guide"),
        ("Product Mockup", "Product_Mockup", "Workbook displayed in device mockup"),
    ]

    selected_images = []
    cols = st.columns(4)
    for idx, (label, key, desc) in enumerate(image_types):
        with cols[idx % 4]:
            if st.checkbox(label, value=True, key=f"img_{key}", help=desc):
                selected_images.append((label, key))

    # Generate button
    if st.button("🎨 Generate All Selected Images", type="primary", use_container_width=True):
        if not selected_images:
            st.error("Please select at least one image type")
            return

        generate_images(
            selected_images, workbook_data,
            brand_name, product_title, subtitle,
            design_theme, custom_width, custom_height,
            mockup_style, background_style,
            image_engine
        )

    # Display generated images
    if 'listing_images' in st.session_state and st.session_state.listing_images:
        st.markdown("---")
        st.markdown("### 🖼️ Generated Images")

        for name, b64_img in st.session_state.listing_images.items():
            with st.expander(f"📸 {name}", expanded=True):
                st.image(f"data:image/png;base64,{b64_img}", use_column_width=True)
                st.download_button(
                    f"⬇️ Download {name}.png",
                    data=base64.b64decode(b64_img),
                    file_name=f"{name}.png",
                    mime="image/png",
                    key=f"dl_{name}"
                )

        # Download all as ZIP
        if st.button("📦 Download All as ZIP", use_container_width=True):
            download_all_images_zip(st.session_state.listing_images)


def generate_images(
    selected_images: List[tuple],
    workbook_data: Dict[str, Any],
    brand_name: str,
    product_title: str,
    subtitle: str,
    design_theme: str,
    width: int,
    height: int,
    mockup_style: str,
    background_style: str,
    image_engine: ImageEngine
):
    """Generate selected marketing images."""
    progress_bar = st.progress(0)
    status_text = st.empty()

    generated = {}

    for idx, (label, key) in enumerate(selected_images):
        status_text.text(f"Generating {label}...")
        progress_bar.progress((idx + 1) / len(selected_images))

        from engines.image_engine import ImageConfig, ImageType

        # Map key to ImageType
        type_map = {
            "Main_Thumbnail": ImageType.MAIN_COVER,
            "Dashboard_Preview": ImageType.DASHBOARD_PREVIEW,
            "Worksheets_Preview": ImageType.WORKSHEET_PREVIEW,
            "Features_Benefits": ImageType.FEATURES_BENEFITS,
            "Whats_Included": ImageType.WHATS_INCLUDED,
            "Compatibility": ImageType.COMPATIBILITY,
            "How_It_Works": ImageType.HOW_IT_WORKS,
            "Product_Mockup": ImageType.PRODUCT_MOCKUP,
        }

        img_type = type_map.get(key, ImageType.MAIN_COVER)

        config = ImageConfig(
            image_type=img_type,
            width=width,
            height=height,
            theme_name=design_theme,
            brand_name=brand_name,
            product_title=product_title,
            subtitle=subtitle,
            background=background_style,
            mockup_style=mockup_style,
        )

        b64_img = image_engine.generate_image(config, workbook_data)

        if b64_img:
            generated[key] = b64_img
        else:
            st.warning(f"Failed to generate {label}")

    progress_bar.progress(1.0)
    status_text.text("Complete!")

    # Store in session state
    st.session_state.listing_images = generated

    # Update stats
    st.session_state.session_stats['images_generated'] += len(generated)

    st.success(f"✅ Generated {len(generated)} images!")
    st.rerun()


def download_all_images_zip(images: Dict[str, str]):
    """Create and offer a ZIP download of all images."""
    import zipfile
    import io

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for name, b64_img in images.items():
            img_bytes = base64.b64decode(b64_img)
            zf.writestr(f"Etsy_Listing_Images/{name}.png", img_bytes)

    zip_buffer.seek(0)

    st.download_button(
        "⬇️ Download All Images (ZIP)",
        data=zip_buffer.read(),
        file_name="Etsy_Listing_Images.zip",
        mime="application/zip",
        use_container_width=True
    )

    st.success("ZIP ready for download!")


# Import base64 at module level
import base64