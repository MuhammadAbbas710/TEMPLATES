"""
Formula Engine for AI Excel Product Studio.
Handles formula generation, validation, and computation.
"""

import re
from typing import Dict, List, Any, Optional, Union, Tuple
from dataclasses import dataclass
from enum import Enum

from utils.validators import FormulaValidator, ValidationResult


class FormulaCategory(Enum):
    """Categories of Excel formulas."""
    MATH = "math"
    STATISTICAL = "statistical"
    LOGICAL = "logical"
    LOOKUP = "lookup"
    DATE_TIME = "date_time"
    TEXT = "text"
    FINANCIAL = "financial"
    INFORMATION = "information"
    ARRAY = "array"


@dataclass
class FormulaTemplate:
    """Template for generating formulas."""
    name: str
    category: FormulaCategory
    template: str
    description: str
    parameters: List[Dict[str, Any]]
    example: str


class FormulaEngine:
    """Engine for generating and managing Excel formulas."""

    # Common formula templates
    TEMPLATES = {
        # Math & Trig
        "SUM": FormulaTemplate(
            name="SUM",
            category=FormulaCategory.MATH,
            template="=SUM({range})",
            description="Adds all numbers in a range",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=SUM(A2:A100)"
        ),
        "SUMIF": FormulaTemplate(
            name="SUMIF",
            category=FormulaCategory.MATH,
            template="=SUMIF({criteria_range}, {criteria}, {sum_range})",
            description="Adds cells that meet a single criterion",
            parameters=[
                {"name": "criteria_range", "type": "range", "required": True},
                {"name": "criteria", "type": "value", "required": True},
                {"name": "sum_range", "type": "range", "required": False},
            ],
            example="=SUMIF(B2:B100, \"Sales\", C2:C100)"
        ),
        "SUMIFS": FormulaTemplate(
            name="SUMIFS",
            category=FormulaCategory.MATH,
            template="=SUMIFS({sum_range}, {criteria_range1}, {criteria1}, {criteria_range2}, {criteria2})",
            description="Adds cells that meet multiple criteria",
            parameters=[
                {"name": "sum_range", "type": "range", "required": True},
                {"name": "criteria_range1", "type": "range", "required": True},
                {"name": "criteria1", "type": "value", "required": True},
                {"name": "criteria_range2", "type": "range", "required": False},
                {"name": "criteria2", "type": "value", "required": False},
            ],
            example="=SUMIFS(C2:C100, B2:B100, \"Sales\", D2:D100, \">1000\")"
        ),
        "ROUND": FormulaTemplate(
            name="ROUND",
            category=FormulaCategory.MATH,
            template="=ROUND({number}, {num_digits})",
            description="Rounds a number to specified digits",
            parameters=[
                {"name": "number", "type": "cell", "required": True},
                {"name": "num_digits", "type": "integer", "required": True},
            ],
            example="=ROUND(A2, 2)"
        ),

        # Statistical
        "AVERAGE": FormulaTemplate(
            name="AVERAGE",
            category=FormulaCategory.STATISTICAL,
            template="=AVERAGE({range})",
            description="Returns the average of a range",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=AVERAGE(B2:B100)"
        ),
        "AVERAGEIF": FormulaTemplate(
            name="AVERAGEIF",
            category=FormulaCategory.STATISTICAL,
            template="=AVERAGEIF({criteria_range}, {criteria}, {average_range})",
            description="Average of cells meeting a criterion",
            parameters=[
                {"name": "criteria_range", "type": "range", "required": True},
                {"name": "criteria", "type": "value", "required": True},
                {"name": "average_range", "type": "range", "required": False},
            ],
            example="=AVERAGEIF(B2:B100, \"Product A\", C2:C100)"
        ),
        "COUNT": FormulaTemplate(
            name="COUNT",
            category=FormulaCategory.STATISTICAL,
            template="=COUNT({range})",
            description="Counts numeric cells in a range",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=COUNT(A2:A100)"
        ),
        "COUNTA": FormulaTemplate(
            name="COUNTA",
            category=FormulaCategory.STATISTICAL,
            template="=COUNTA({range})",
            description="Counts non-empty cells in a range",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=COUNTA(A2:A100)"
        ),
        "COUNTIF": FormulaTemplate(
            name="COUNTIF",
            category=FormulaCategory.STATISTICAL,
            template="=COUNTIF({range}, {criteria})",
            description="Counts cells meeting a criterion",
            parameters=[
                {"name": "range", "type": "range", "required": True},
                {"name": "criteria", "type": "value", "required": True},
            ],
            example="=COUNTIF(B2:B100, \"Completed\")"
        ),
        "COUNTIFS": FormulaTemplate(
            name="COUNTIFS",
            category=FormulaCategory.STATISTICAL,
            template="=COUNTIFS({criteria_range1}, {criteria1}, {criteria_range2}, {criteria2})",
            description="Counts cells meeting multiple criteria",
            parameters=[
                {"name": "criteria_range1", "type": "range", "required": True},
                {"name": "criteria1", "type": "value", "required": True},
                {"name": "criteria_range2", "type": "range", "required": False},
                {"name": "criteria2", "type": "value", "required": False},
            ],
            example="=COUNTIFS(B2:B100, \"Sales\", C2:C100, \">1000\")"
        ),
        "MIN": FormulaTemplate(
            name="MIN",
            category=FormulaCategory.STATISTICAL,
            template="=MIN({range})",
            description="Returns the minimum value",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=MIN(C2:C100)"
        ),
        "MAX": FormulaTemplate(
            name="MAX",
            category=FormulaCategory.STATISTICAL,
            template="=MAX({range})",
            description="Returns the maximum value",
            parameters=[{"name": "range", "type": "range", "required": True}],
            example="=MAX(C2:C100)"
        ),

        # Logical
        "IF": FormulaTemplate(
            name="IF",
            category=FormulaCategory.LOGICAL,
            template="=IF({condition}, {value_if_true}, {value_if_false})",
            description="Returns one value if true, another if false",
            parameters=[
                {"name": "condition", "type": "expression", "required": True},
                {"name": "value_if_true", "type": "value", "required": True},
                {"name": "value_if_false", "type": "value", "required": True},
            ],
            example="=IF(A2>100, \"High\", \"Low\")"
        ),
        "IFERROR": FormulaTemplate(
            name="IFERROR",
            category=FormulaCategory.LOGICAL,
            template="=IFERROR({value}, {value_if_error})",
            description="Returns alternative if formula errors",
            parameters=[
                {"name": "value", "type": "expression", "required": True},
                {"name": "value_if_error", "type": "value", "required": True},
            ],
            example="=IFERROR(VLOOKUP(A2, B:C, 2, FALSE), \"Not Found\")"
        ),
        "IFS": FormulaTemplate(
            name="IFS",
            category=FormulaCategory.LOGICAL,
            template="=IFS({condition1}, {value1}, {condition2}, {value2})",
            description="Multiple conditions, returns first true",
            parameters=[
                {"name": "condition1", "type": "expression", "required": True},
                {"name": "value1", "type": "value", "required": True},
                {"name": "condition2", "type": "expression", "required": False},
                {"name": "value2", "type": "value", "required": False},
            ],
            example="=IFS(A2>90, \"A\", A2>80, \"B\", A2>70, \"C\", TRUE, \"F\")"
        ),
        "AND": FormulaTemplate(
            name="AND",
            category=FormulaCategory.LOGICAL,
            template="=AND({condition1}, {condition2})",
            description="Returns TRUE if all conditions are true",
            parameters=[
                {"name": "condition1", "type": "expression", "required": True},
                {"name": "condition2", "type": "expression", "required": True},
            ],
            example="=AND(A2>0, A2<100)"
        ),
        "OR": FormulaTemplate(
            name="OR",
            category=FormulaCategory.LOGICAL,
            template="=OR({condition1}, {condition2})",
            description="Returns TRUE if any condition is true",
            parameters=[
                {"name": "condition1", "type": "expression", "required": True},
                {"name": "condition2", "type": "expression", "required": True},
            ],
            example="=OR(A2=\"Yes\", B2=\"Yes\")"
        ),

        # Lookup & Reference
        "VLOOKUP": FormulaTemplate(
            name="VLOOKUP",
            category=FormulaCategory.LOOKUP,
            template="=VLOOKUP({lookup_value}, {table_array}, {col_index_num}, {range_lookup})",
            description="Vertical lookup in first column",
            parameters=[
                {"name": "lookup_value", "type": "cell", "required": True},
                {"name": "table_array", "type": "range", "required": True},
                {"name": "col_index_num", "type": "integer", "required": True},
                {"name": "range_lookup", "type": "boolean", "required": False, "default": "FALSE"},
            ],
            example="=VLOOKUP(A2, Products!A:D, 3, FALSE)"
        ),
        "XLOOKUP": FormulaTemplate(
            name="XLOOKUP",
            category=FormulaCategory.LOOKUP,
            template="=XLOOKUP({lookup_value}, {lookup_array}, {return_array}, {if_not_found}, {match_mode}, {search_mode})",
            description="Modern flexible lookup",
            parameters=[
                {"name": "lookup_value", "type": "cell", "required": True},
                {"name": "lookup_array", "type": "range", "required": True},
                {"name": "return_array", "type": "range", "required": True},
                {"name": "if_not_found", "type": "value", "required": False},
                {"name": "match_mode", "type": "integer", "required": False, "default": "0"},
                {"name": "search_mode", "type": "integer", "required": False, "default": "1"},
            ],
            example="=XLOOKUP(A2, Products!A:A, Products!C:C, \"Not Found\")"
        ),
        "INDEX": FormulaTemplate(
            name="INDEX",
            category=FormulaCategory.LOOKUP,
            template="=INDEX({array}, {row_num}, {col_num})",
            description="Returns value at position in array",
            parameters=[
                {"name": "array", "type": "range", "required": True},
                {"name": "row_num", "type": "integer", "required": True},
                {"name": "col_num", "type": "integer", "required": False},
            ],
            example="=INDEX(B2:D10, 3, 2)"
        ),
        "MATCH": FormulaTemplate(
            name="MATCH",
            category=FormulaCategory.LOOKUP,
            template="=MATCH({lookup_value}, {lookup_array}, {match_type})",
            description="Returns position of value in range",
            parameters=[
                {"name": "lookup_value", "type": "cell", "required": True},
                {"name": "lookup_array", "type": "range", "required": True},
                {"name": "match_type", "type": "integer", "required": False, "default": "0"},
            ],
            example="=MATCH(A2, B2:B100, 0)"
        ),

        # Date & Time
        "TODAY": FormulaTemplate(
            name="TODAY",
            category=FormulaCategory.DATE_TIME,
            template="=TODAY()",
            description="Returns current date",
            parameters=[],
            example="=TODAY()"
        ),
        "NOW": FormulaTemplate(
            name="NOW",
            category=FormulaCategory.DATE_TIME,
            template="=NOW()",
            description="Returns current date and time",
            parameters=[],
            example="=NOW()"
        ),
        "DATE": FormulaTemplate(
            name="DATE",
            category=FormulaCategory.DATE_TIME,
            template="=DATE({year}, {month}, {day})",
            description="Creates date from components",
            parameters=[
                {"name": "year", "type": "integer", "required": True},
                {"name": "month", "type": "integer", "required": True},
                {"name": "day", "type": "integer", "required": True},
            ],
            example="=DATE(2024, 12, 31)"
        ),
        "EOMONTH": FormulaTemplate(
            name="EOMONTH",
            category=FormulaCategory.DATE_TIME,
            template="=EOMONTH({start_date}, {months})",
            description="End of month N months from start",
            parameters=[
                {"name": "start_date", "type": "cell", "required": True},
                {"name": "months", "type": "integer", "required": True},
            ],
            example="=EOMONTH(A2, 1)"
        ),
        "WORKDAY": FormulaTemplate(
            name="WORKDAY",
            category=FormulaCategory.DATE_TIME,
            template="=WORKDAY({start_date}, {days}, {holidays})",
            description="Date N workdays from start",
            parameters=[
                {"name": "start_date", "type": "cell", "required": True},
                {"name": "days", "type": "integer", "required": True},
                {"name": "holidays", "type": "range", "required": False},
            ],
            example="=WORKDAY(A2, 10)"
        ),
        "DATEDIF": FormulaTemplate(
            name="DATEDIF",
            category=FormulaCategory.DATE_TIME,
            template="=DATEDIF({start_date}, {end_date}, {unit})",
            description="Difference between dates",
            parameters=[
                {"name": "start_date", "type": "cell", "required": True},
                {"name": "end_date", "type": "cell", "required": True},
                {"name": "unit", "type": "text", "required": True, "default": "\"d\""},
            ],
            example="=DATEDIF(A2, B2, \"d\")"
        ),

        # Text
        "CONCAT": FormulaTemplate(
            name="CONCAT",
            category=FormulaCategory.TEXT,
            template="=CONCAT({text1}, {text2})",
            description="Combines text strings",
            parameters=[
                {"name": "text1", "type": "cell", "required": True},
                {"name": "text2", "type": "cell", "required": True},
            ],
            example="=CONCAT(A2, \" \", B2)"
        ),
        "TEXT": FormulaTemplate(
            name="TEXT",
            category=FormulaCategory.TEXT,
            template="=TEXT({value}, {format_text})",
            description="Formats number as text",
            parameters=[
                {"name": "value", "type": "cell", "required": True},
                {"name": "format_text", "type": "text", "required": True},
            ],
            example="=TEXT(A2, \"$#,##0.00\")"
        ),
        "LEFT": FormulaTemplate(
            name="LEFT",
            category=FormulaCategory.TEXT,
            template="=LEFT({text}, {num_chars})",
            description="Extracts leftmost characters",
            parameters=[
                {"name": "text", "type": "cell", "required": True},
                {"name": "num_chars", "type": "integer", "required": True},
            ],
            example="=LEFT(A2, 3)"
        ),
        "RIGHT": FormulaTemplate(
            name="RIGHT",
            category=FormulaCategory.TEXT,
            template="=RIGHT({text}, {num_chars})",
            description="Extracts rightmost characters",
            parameters=[
                {"name": "text", "type": "cell", "required": True},
                {"name": "num_chars", "type": "integer", "required": True},
            ],
            example="=RIGHT(A2, 4)"
        ),
        "TRIM": FormulaTemplate(
            name="TRIM",
            category=FormulaCategory.TEXT,
            template="=TRIM({text})",
            description="Removes extra spaces",
            parameters=[{"name": "text", "type": "cell", "required": True}],
            example="=TRIM(A2)"
        ),

        # Financial
        "PMT": FormulaTemplate(
            name="PMT",
            category=FormulaCategory.FINANCIAL,
            template="=PMT({rate}, {nper}, {pv}, {fv}, {type})",
            description="Loan payment calculation",
            parameters=[
                {"name": "rate", "type": "cell", "required": True},
                {"name": "nper", "type": "cell", "required": True},
                {"name": "pv", "type": "cell", "required": True},
                {"name": "fv", "type": "cell", "required": False, "default": "0"},
                {"name": "type", "type": "integer", "required": False, "default": "0"},
            ],
            example="=PMT(A2/12, B2, -C2)"
        ),

        # Information
        "ISBLANK": FormulaTemplate(
            name="ISBLANK",
            category=FormulaCategory.INFORMATION,
            template="=ISBLANK({value})",
            description="Checks if cell is empty",
            parameters=[{"name": "value", "type": "cell", "required": True}],
            example="=ISBLANK(A2)"
        ),
        "ISERROR": FormulaTemplate(
            name="ISERROR",
            category=FormulaCategory.INFORMATION,
            template="=ISERROR({value})",
            description="Checks if value is an error",
            parameters=[{"name": "value", "type": "expression", "required": True}],
            example="=ISERROR(VLOOKUP(A2, B:C, 2, FALSE))"
        ),
        "ISNUMBER": FormulaTemplate(
            name="ISNUMBER",
            category=FormulaCategory.INFORMATION,
            template="=ISNUMBER({value})",
            description="Checks if value is a number",
            parameters=[{"name": "value", "type": "cell", "required": True}],
            example="=ISNUMBER(A2)"
        ),

        # Array (Modern Excel)
        "FILTER": FormulaTemplate(
            name="FILTER",
            category=FormulaCategory.ARRAY,
            template="=FILTER({array}, {include}, {if_empty})",
            description="Filters array based on condition",
            parameters=[
                {"name": "array", "type": "range", "required": True},
                {"name": "include", "type": "expression", "required": True},
                {"name": "if_empty", "type": "value", "required": False},
            ],
            example="=FILTER(A2:C100, B2:B100=\"Sales\", \"No data\")"
        ),
        "UNIQUE": FormulaTemplate(
            name="UNIQUE",
            category=FormulaCategory.ARRAY,
            template="=UNIQUE({array}, {by_col}, {exactly_once})",
            description="Returns unique values",
            parameters=[
                {"name": "array", "type": "range", "required": True},
                {"name": "by_col", "type": "boolean", "required": False, "default": "FALSE"},
                {"name": "exactly_once", "type": "boolean", "required": False, "default": "FALSE"},
            ],
            example="=UNIQUE(A2:A100)"
        ),
        "SORT": FormulaTemplate(
            name="SORT",
            category=FormulaCategory.ARRAY,
            template="=SORT({array}, {sort_index}, {sort_order}, {by_col})",
            description="Sorts array",
            parameters=[
                {"name": "array", "type": "range", "required": True},
                {"name": "sort_index", "type": "integer", "required": True},
                {"name": "sort_order", "type": "integer", "required": False, "default": "1"},
                {"name": "by_col", "type": "boolean", "required": False, "default": "FALSE"},
            ],
            example="=SORT(A2:C100, 3, -1)"
        ),
    }

    def __init__(self):
        self.validator = FormulaValidator()

    def get_template(self, name: str) -> Optional[FormulaTemplate]:
        """Get a formula template by name."""
        return self.TEMPLATES.get(name.upper())

    def list_templates(self, category: Optional[FormulaCategory] = None) -> List[FormulaTemplate]:
        """List all formula templates, optionally filtered by category."""
        templates = list(self.TEMPLATES.values())
        if category:
            templates = [t for t in templates if t.category == category]
        return sorted(templates, key=lambda t: t.name)

    def build_formula(self, template_name: str, parameters: Dict[str, Any]) -> str:
        """Build a formula from a template and parameters."""
        template = self.get_template(template_name)
        if not template:
            raise ValueError(f"Unknown template: {template_name}")

        formula = template.template
        for param in template.parameters:
            param_name = param["name"]
            if param_name in parameters:
                value = parameters[param_name]
                # Format value based on type
                if param["type"] == "text" and not isinstance(value, (int, float, bool)):
                    if not (isinstance(value, str) and value.startswith('"') and value.endswith('"')):
                        value = f'"{value}"'
                elif param["type"] == "boolean":
                    value = "TRUE" if value else "FALSE"
                elif param["type"] == "range" and not isinstance(value, str):
                    value = str(value)
                formula = formula.replace(f"{{{param_name}}}", str(value))
            elif param.get("default") is not None:
                formula = formula.replace(f"{{{param_name}}}", param["default"])
            elif param.get("required"):
                raise ValueError(f"Required parameter missing: {param_name}")

        return formula

    def validate_formula(self, formula: str) -> ValidationResult:
        """Validate a formula using the formula validator."""
        return self.validator.validate_formula(formula)

    def suggest_formulas_for_column(
        self,
        column_name: str,
        data_type: str,
        related_columns: List[str],
        worksheet_context: Dict[str, Any]
    ) -> List[Dict[str, Any]]:
        """Suggest appropriate formulas for a column based on context."""
        suggestions = []

        col_lower = column_name.lower()

        # Running total / balance
        if any(kw in col_lower for kw in ['balance', 'running', 'cumulative']):
            suggestions.append({
                "template": "SUM",
                "formula": f"=SUM($C$2:C2)",
                "description": "Running total from top to current row",
                "confidence": 0.9
            })

        # Percentage of total
        if any(kw in col_lower for kw in ['pct', 'percent', 'percentage', 'share']):
            suggestions.append({
                "template": "DIVISION",
                "formula": f"=C2/SUM($C$2:$C$100)",
                "description": "Percentage of column total",
                "confidence": 0.8
            })

        # Status based on another column
        if any(kw in col_lower for kw in ['status', 'flag', 'alert']):
            if 'amount' in str(related_columns).lower() or 'value' in str(related_columns).lower():
                suggestions.append({
                    "template": "IF",
                    "formula": f"=IF(C2>1000, \"High\", IF(C2>100, \"Medium\", \"Low\"))",
                    "description": "Status based on amount thresholds",
                    "confidence": 0.7
                })

        # Lookup from another sheet
        if any(kw in col_lower for kw in ['name', 'category', 'product', 'customer']):
            suggestions.append({
                "template": "VLOOKUP",
                "formula": f"=VLOOKUP(A2, Reference!A:B, 2, FALSE)",
                "description": "Lookup name from reference table",
                "confidence": 0.6
            })

        # Date calculations
        if any(kw in col_lower for kw in ['age', 'days', 'duration', 'elapsed']):
            suggestions.append({
                "template": "DATEDIF",
                "formula": f"=DATEDIF(B2, TODAY(), \"d\")",
                "description": "Days between date and today",
                "confidence": 0.8
            })

        # Commission/bonus calculation
        if any(kw in col_lower for kw in ['commission', 'bonus', 'incentive']):
            suggestions.append({
                "template": "IF",
                "formula": f"=IF(C2>10000, C2*0.1, IF(C2>5000, C2*0.05, C2*0.02))",
                "description": "Tiered commission calculation",
                "confidence": 0.7
            })

        # Year/month extraction
        if 'year' in col_lower:
            suggestions.append({
                "template": "YEAR",
                "formula": f"=YEAR(B2)",
                "description": "Extract year from date",
                "confidence": 0.9
            })
        if 'month' in col_lower:
            suggestions.append({
                "template": "MONTH",
                "formula": f"=MONTH(B2)",
                "description": "Extract month from date",
                "confidence": 0.9
            })

        # Sort by confidence
        suggestions.sort(key=lambda x: x["confidence"], reverse=True)
        return suggestions

    def generate_kpi_formulas(self, worksheet_name: str, data_range: str, kpi_definitions: List[Dict[str, Any]]) -> List[Dict[str, str]]:
        """Generate KPI formulas for a dashboard."""
        formulas = []

        for kpi in kpi_definitions:
            kpi_type = kpi.get('type', 'sum')
            column = kpi.get('column', 'C')
            label = kpi.get('label', 'KPI')

            if kpi_type == 'sum':
                formula = f"=SUM({worksheet_name}!{column}:{column})"
            elif kpi_type == 'average':
                formula = f"=AVERAGE({worksheet_name}!{column}:{column})"
            elif kpi_type == 'count':
                formula = f"=COUNTA({worksheet_name}!{column}:{column})"
            elif kpi_type == 'countif':
                criteria = kpi.get('criteria', '""')
                formula = f"=COUNTIF({worksheet_name}!{column}:{column}, {criteria})"
            elif kpi_type == 'sumif':
                criteria_range = kpi.get('criteria_range', f"{worksheet_name}!A:A")
                criteria = kpi.get('criteria', '""')
                sum_range = kpi.get('sum_range', f"{worksheet_name}!{column}:{column}")
                formula = f"=SUMIF({criteria_range}, {criteria}, {sum_range})"
            elif kpi_type == 'max':
                formula = f"=MAX({worksheet_name}!{column}:{column})"
            elif kpi_type == 'min':
                formula = f"=MIN({worksheet_name}!{column}:{column})"
            elif kpi_type == 'percentage':
                numerator = kpi.get('numerator', f"{worksheet_name}!{column}:{column}")
                denominator = kpi.get('denominator', f"{worksheet_name}!{column}:{column}")
                formula = f"={numerator}/{denominator}"
            else:
                formula = f"=SUM({worksheet_name}!{column}:{column})"

            formulas.append({
                "label": label,
                "formula": formula,
                "format": kpi.get('format', 'number')
            })

        return formulas


def create_formula_engine() -> FormulaEngine:
    """Factory function to create a formula engine."""
    return FormulaEngine()