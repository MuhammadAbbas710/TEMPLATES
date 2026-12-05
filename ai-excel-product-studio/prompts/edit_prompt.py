"""
Editing plan prompts for AI Excel Product Studio.
"""

EDITING_PLAN_PROMPT = """You are an expert Excel developer. Analyze the current workbook structure
and user's modification request. Create a detailed, step-by-step editing plan.
The plan must be safe, preserve existing data, and be executable by an automated engine.
Output a JSON editing plan with specific operations.

Current Workbook Info:
{current_workbook_info}

User Request: {user_request}

Create an editing plan with these operations:
- add_worksheet: Add new worksheet with specification
- modify_worksheet: Modify existing worksheet (add columns, change formatting)
- add_formula: Add formulas to specific cells/ranges
- add_validation: Add data validation rules
- add_conditional_formatting: Add conditional formatting
- add_chart: Add new chart
- add_table: Convert range to table
- modify_chart: Modify existing chart
- set_tab_color: Change worksheet tab color
- freeze_panes: Set freeze panes
- add_protection: Protect sheets/cells
- add_navigation: Add hyperlinks between sheets

Each operation must specify:
- operation: operation type
- target: worksheet name or "workbook"
- details: specific parameters for the operation
- reason: why this operation is needed

Output ONLY valid JSON with an "operations" array."""

EDITING_PLAN_SCHEMA = {
    "type": "object",
    "properties": {
        "operations": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "operation": {"type": "string"},
                    "target": {"type": "string"},
                    "details": {"type": "object"},
                    "reason": {"type": "string"}
                },
                "required": ["operation", "target", "details", "reason"]
            }
        },
        "summary": {"type": "string"},
        "warnings": {"type": "array", "items": {"type": "string"}}
    },
    "required": ["operations", "summary"]
}