"""
Dashboard recommendation prompts for AI Excel Product Studio.
"""

DASHBOARD_RECOMMENDATIONS_PROMPT = """You are a data visualization expert. Analyze the workbook structure
and recommend optimal dashboards, charts, and KPIs.
Provide specific, actionable recommendations with chart types, data ranges, and configurations.

Workbook Specification:
{workbook_spec}

Data Sample: {data_sample}

Recommend:
1. Dashboard worksheets to add
2. KPI cards with formulas
3. Charts for each worksheet (type, data range, configuration)
4. Cross-sheet summary views
5. Conditional formatting for alerts
6. Navigation structure

Output JSON with recommendations array."""

DASHBOARD_RECOMMENDATIONS_SCHEMA = {
    "type": "object",
    "properties": {
        "recommendations": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "type": {"type": "string", "enum": ["dashboard", "chart", "kpi", "conditional_format", "navigation"]},
                    "target_worksheet": {"type": "string"},
                    "title": {"type": "string"},
                    "description": {"type": "string"},
                    "config": {"type": "object"},
                    "priority": {"type": "integer"}
                },
                "required": ["type", "target_worksheet", "title", "config"]
            }
        }
    },
    "required": ["recommendations"]
}