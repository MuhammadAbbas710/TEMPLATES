"""
Tutorial script prompts for AI Excel Product Studio.
"""

TUTORIAL_SCRIPT_PROMPT = """You are an instructional designer creating video tutorials for Excel products.
Create a clear, engaging script that walks users through the workbook.
Include timing, visual cues, and narration text.

Workbook Specification:
{workbook_spec}

Video Duration: {video_duration} seconds
Style: {style}

Create a tutorial script with:
1. Introduction (10-15% of time)
2. Workbook overview (15-20%)
3. Worksheet-by-worksheet walkthrough (50-60%)
4. Data entry demonstration (10-15%)
5. Dashboard/formula explanation (10%)
6. Tips and troubleshooting (5-10%)
7. Conclusion (5%)

For each section, provide:
- Section title
- Duration in seconds
- Narration text
- Visual cues (what to show on screen)
- Highlight areas (specific cells/ranges to emphasize)
- Key points to cover

Output JSON with scenes array."""

TUTORIAL_SCRIPT_SCHEMA = {
    "type": "object",
    "properties": {
        "scenes": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "section": {"type": "string"},
                    "duration": {"type": "integer"},
                    "narration": {"type": "string"},
                    "visual_cues": {"type": "array", "items": {"type": "string"}},
                    "highlights": {"type": "array", "items": {"type": "string"}},
                    "key_points": {"type": "array", "items": {"type": "string"}}
                },
                "required": ["section", "duration", "narration"]
            }
        },
        "total_duration": {"type": "integer"},
        "style": {"type": "string"}
    },
    "required": ["scenes", "total_duration"]
}

PDF_CONTENT_PROMPT = """You are a technical writer creating user guides for Excel products.
Create comprehensive, well-structured documentation.
Include practical examples and troubleshooting.

Workbook Specification:
{workbook_spec}

Create a PDF user guide with these sections:
1. Product Title & Introduction
2. Getting Started (requirements, opening, enabling content)
3. Worksheet Explanations
4. Data Entry Instructions
5. Formula Explanations
6. Dashboard Instructions
7. Customization Instructions
8. Troubleshooting
9. Compatibility Information

For each section, provide:
- Section title
- Content (markdown-formatted)
- Any screenshots needed (descriptions)
- Cross-references

Output JSON with sections array."""

PDF_CONTENT_SCHEMA = {
    "type": "object",
    "properties": {
        "sections": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "content": {"type": "string"},
                    "screenshots": {"type": "array", "items": {"type": "string"}},
                    "cross_references": {"type": "array", "items": {"type": "string"}}
                },
                "required": ["title", "content"]
            }
        },
        "appendices": {"type": "array", "items": {"type": "object"}}
    },
    "required": ["sections"]
}