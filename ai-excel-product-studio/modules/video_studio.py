"""
Instructional Video Studio module for AI Excel Product Studio.
Generate tutorial videos for workbook products.
"""

import streamlit as st
import base64
import json
from typing import Dict, Any, List, Optional
from datetime import datetime

from engines import (
    get_ai_engine, AIResponse,
    create_video_engine, VideoEngine,
    create_preview_engine, PreviewEngine
)
from config import get_config
from utils.helpers import get_timestamp_str


def render():
    """Render the Instructional Video Studio page."""
    st.markdown("## 🎬 Instructional Video Studio")
    st.markdown("Generate professional tutorial videos for your Excel workbook products.")

    # Initialize engines
    ai_engine = get_ai_engine()
    video_engine = create_video_engine()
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

    # Video configuration
    st.markdown("### 🎥 Video Configuration")

    col1, col2 = st.columns(2)

    with col1:
        video_duration = st.slider(
            "Target Duration (seconds)",
            min_value=30,
            max_value=600,
            value=120,
            step=15,
            help="Approximate total video length"
        )

        aspect_ratio = st.selectbox(
            "Aspect Ratio",
            ["16:9", "4:3", "1:1"],
            help="Video aspect ratio"
        )

        style = st.selectbox(
            "Tutorial Style",
            ["professional", "friendly", "technical", "quick"],
            help="Presentation style"
        )

    with col2:
        voice_enabled = st.checkbox(
            "Enable Voice Narration",
            value=False,
            help="Generate text-to-speech narration (requires TTS service)"
        )

        subtitles_enabled = st.checkbox(
            "Enable Subtitles",
            value=True,
            help="Show narration text as subtitles"
        )

        background_music = st.checkbox(
            "Background Music",
            value=False,
            help="Add subtle background music"
        )

        include_script = st.checkbox(
            "Include Script PDF",
            value=True,
            help="Generate downloadable script document"
        )

    # Preview workbook structure
    workbook_spec = st.session_state.workbook_spec
    worksheets = workbook_spec.get('worksheets', [])

    st.markdown("### 📋 Video Structure Preview")
    st.markdown(f"**Workbook:** {workbook_spec.get('title', 'Untitled')}")
    st.markdown(f"**Worksheets:** {len(worksheets)}")

    # Estimated time breakdown
    intro_time = int(video_duration * 0.10)
    overview_time = int(video_duration * 0.15)
    worksheet_time = int(video_duration * 0.50)
    demo_time = int(video_duration * 0.15)
    tips_time = int(video_duration * 0.05)
    outro_time = video_duration - intro_time - overview_time - worksheet_time - demo_time - tips_time

    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Intro", f"{intro_time}s")
        st.metric("Overview", f"{overview_time}s")
    with col2:
        st.metric("Worksheets", f"{worksheet_time}s")
        st.metric("Demo", f"{demo_time}s")
    with col3:
        st.metric("Tips", f"{tips_time}s")
        st.metric("Outro", f"{outro_time}s")

    # Scene breakdown
    with st.expander("📝 Estimated Scene Breakdown"):
        scenes = [
            ("Introduction", intro_time, "Title, overview, what you'll learn"),
            ("Workbook Overview", overview_time, f"{len(worksheets)} worksheets: {', '.join([ws.get('name', '') for ws in worksheets])}"),
        ]

        time_per_sheet = worksheet_time // max(1, len(worksheets))
        for ws in worksheets:
            scenes.append((f"Worksheet: {ws.get('name', 'Sheet')}", time_per_sheet, ws.get('purpose', '')))

        scenes.extend([
            ("Data Entry Demo", demo_time, "Entering data, dropdowns, auto-calculation"),
            ("Tips & Troubleshooting", tips_time, "Best practices, common issues"),
            ("Conclusion", outro_time, "Summary, PDF guide reference"),
        ])

        for name, duration, desc in scenes:
            st.markdown(f"  • **{name}** ({duration}s) — {desc}")

    # Generate button
    st.markdown("---")
    if st.button("🎬 Generate Tutorial Video", type="primary", use_container_width=True):
        generate_video(
            workbook_spec, video_duration, aspect_ratio,
            voice_enabled, subtitles_enabled, background_music,
            style, ai_engine, video_engine
        )

    # Display results
    if 'tutorial_video' in st.session_state and st.session_state.tutorial_video:
        video_data = st.session_state.tutorial_video

        st.markdown("---")
        st.markdown("### 🎞️ Generated Video")

        if video_data.get('video_base64'):
            # Video player
            video_bytes = base64.b64decode(video_data['video_base64'])
            st.video(video_bytes)

            # Download button
            st.download_button(
                "⬇️ Download Video (MP4)",
                data=video_bytes,
                file_name="tutorial_video.mp4",
                mime="video/mp4",
                use_container_width=True
            )
        else:
            st.info("Video rendering not available (requires FFmpeg). Script and scene plan provided below.")

        # Script
        if video_data.get('script'):
            with st.expander("📄 Video Script", expanded=True):
                st.markdown(video_data['script'])

            if include_script:
                st.download_button(
                    "⬇️ Download Script (TXT)",
                    data=video_data['script'].encode('utf-8'),
                    file_name="tutorial_script.txt",
                    mime="text/plain",
                    use_container_width=True
                )

        # Scene plan
        if video_data.get('scenes'):
            with st.expander("🎬 Scene Plan"):
                for i, scene in enumerate(video_data['scenes']):
                    st.markdown(f"**Scene {i+1}: {scene.get('section', 'Unknown')}** ({scene.get('duration', 0)}s)")
                    st.caption(f"Visual: {scene.get('visual_type', 'N/A')}")
                    st.caption(f"Narration: {scene.get('narration', '')[:100]}...")
                    if scene.get('key_points'):
                        st.caption(f"Key Points: {', '.join(scene['key_points'])}")

        # Update stats
        if 'videos_generated' not in st.session_state.session_stats:
            st.session_state.session_stats['videos_generated'] = 0
        st.session_state.session_stats['videos_generated'] += 1


def generate_video(
    workbook_spec: Dict[str, Any],
    video_duration: int,
    aspect_ratio: str,
    voice_enabled: bool,
    subtitles_enabled: bool,
    background_music: bool,
    style: str,
    ai_engine,
    video_engine: VideoEngine
):
    """Generate the tutorial video."""
    # Prepare workbook previews
    workbook_previews = {}
    if 'generated_workbook' in st.session_state and st.session_state.generated_workbook:
        from engines import create_preview_engine
        preview_engine = create_preview_engine()
        workbook_previews = preview_engine.generate_workbook_preview(st.session_state.generated_workbook)

    # Configure video engine
    from engines.video_engine import VideoConfig
    video_config = VideoConfig(
        width=1920 if aspect_ratio == "16:9" else 1440 if aspect_ratio == "4:3" else 1080,
        height=1080 if aspect_ratio == "16:9" else 1080 if aspect_ratio == "4:3" else 1080,
        fps=30,
        duration=video_duration,
        aspect_ratio=aspect_ratio,
        voice_enabled=voice_enabled,
        subtitles_enabled=subtitles_enabled,
        background_music=background_music,
        style=style,
        theme_name=workbook_spec.get('design_theme', 'Modern Professional'),
    )
    video_engine.video_config = video_config

    with st.spinner("🤖 AI is creating video script and scenes..."):
        # First generate script
        script_response = ai_engine.generate_tutorial_script(
            workbook_spec=workbook_spec,
            video_duration=video_duration,
            style=style
        )

    if not script_response.success:
        st.error(f"❌ Script generation failed: {script_response.error}")
        return

    scenes_data = script_response.data.get('scenes', [])

    # Convert to VideoScene objects
    from engines.video_engine import VideoScene
    scenes = []
    for s in scenes_data:
        scenes.append(VideoScene(
            section=s.get('section', ''),
            duration=s.get('duration', 0),
            narration=s.get('narration', ''),
            visual_type=s.get('visual_type', 'text_slide'),
            visual_data=s.get('visual_data', {}),
            highlights=s.get('highlights', []),
            key_points=s.get('key_points', [])
        ))

    # Generate video
    with st.spinner("🎬 Rendering video (this may take a minute)..."):
        result = video_engine.generate_tutorial_video(
            workbook_spec=workbook_spec,
            video_config=video_config,
            workbook_previews=workbook_previews
        )

    if not result.get('success', False):
        st.error(f"❌ Video generation failed: {result.get('error', 'Unknown error')}")

        # Still provide script
        if result.get('script'):
            st.info("📄 Script generated successfully. You can use this to create the video manually.")
            st.session_state.tutorial_video = {
                'video_base64': None,
                'script': result['script'],
                'scenes': result.get('scenes', []),
                'fallback': True
            }
        return

    # Store result
    st.session_state.tutorial_video = result
    st.success("✅ Video generated successfully!")
    st.rerun()