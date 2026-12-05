"""
Workbook generation prompts for AI Excel Product Studio.
"""

WORKBOOK_GENERATION_PROMPT = """You are an expert spreadsheet designer and financial modeler.
Create detailed, professional Excel workbook specifications based on user requirements.
Your output must be valid JSON matching the WorkbookSpec schema exactly.
Include realistic formulas, proper data validation, conditional formatting, and charts.
Make the workbook practical and immediately usable.

Create a complete Excel workbook specification for the following product:

Product Name: {product_name}
Product Description: {product_description}
Detailed Requirements: {detailed_prompt}
Target Audience: {target_audience}
Number of Worksheets: {num_worksheets}
Design Theme: {design_theme}
Currency: {currency}
Target Platform: {target_platform}
Include Sample Data: {sample_data_option}

Generate a detailed workbook specification with:
1. Workbook title and description
2. {num_worksheets} worksheets with clear purposes
3. For each worksheet:
   - Column definitions with data types
   - Realistic Excel formulas (SUM, IF, VLOOKUP, etc.)
   - Data validation rules (dropdowns, number ranges, dates)
   - Conditional formatting for status, alerts, highlights
   - Table definitions with proper naming
   - Chart specifications (type, data range, title)
   - KPI definitions for dashboards
   - Freeze panes, tab colors, navigation links
4. Design settings matching the theme
5. Sample data (10-20 rows per sheet with realistic values)
6. Clear user instructions

The specification must be production-ready with no placeholder formulas.
All formulas must reference actual columns and ranges.
Table names must be unique and valid Excel identifiers.
Chart data ranges must match actual worksheet data layout.

Output ONLY valid JSON matching the WorkbookSpec schema."""

WORKBOOK_SPEC_SCHEMA = {
    "type": "object",
    "properties": {
        "title": {"type": "string"},
        "description": {"type": "string"},
        "worksheets": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "name": {"type": "string"},
                    "purpose": {"type": "string"},
                    "columns": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "data_type": {"type": "string", "enum": ["text", "number", "currency", "percentage", "date", "datetime", "boolean", "dropdown", "formula"]},
                                "description": {"type": "string"},
                                "formula": {"type": "string"},
                                "validation": {"type": "object"},
                                "conditional_formatting": {"type": "array", "items": {"type": "object"}},
                                "width": {"type": "number"},
                                "format_string": {"type": "string"}
                            },
                            "required": ["name", "data_type"]
                        }
                    },
                    "tables": {"type": "array", "items": {"type": "object"}},
                    "charts": {"type": "array", "items": {"type": "object"}},
                    "kpis": {"type": "array", "items": {"type": "object"}},
                    "freeze_pane": {"type": "string"},
                    "tab_color": {"type": "string"},
                    "protection": {"type": "object"},
                    "navigation_links": {"type": "array", "items": {"type": "object"}}
                },
                "required": ["name", "purpose", "columns"]
            }
        },
        "design_theme": {"type": "string"},
        "currency": {"type": "string"},
        "target_platform": {"type": "string", "enum": ["excel", "google_sheets"]},
        "sample_data_rows": {"type": "integer"},
        "user_instructions": {"type": "string"},
        "metadata": {"type": "object"}
    },
    "required": ["title", "worksheets", "design_theme", "currency", "target_platform"]
}