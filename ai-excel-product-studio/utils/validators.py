"""
Validation utilities for AI Excel Product Studio.
Validates workbook specifications, formulas, and data structures.
"""

import re
from typing import Any, Dict, List, Optional, Tuple, Union
from dataclasses import dataclass
from enum import Enum

from pydantic import BaseModel, Field, field_validator, model_validator


class DataType(str, Enum):
    """Supported data types for workbook columns."""
    TEXT = "text"
    NUMBER = "number"
    CURRENCY = "currency"
    PERCENTAGE = "percentage"
    DATE = "date"
    DATETIME = "datetime"
    BOOLEAN = "boolean"
    DROPDOWN = "dropdown"
    FORMULA = "formula"


class ChartType(str, Enum):
    """Supported chart types."""
    BAR = "bar"
    COLUMN = "column"
    LINE = "line"
    PIE = "pie"
    DOUGHNUT = "doughnut"
    AREA = "area"
    SCATTER = "scatter"
    RADAR = "radar"
    COMBO = "combo"


class ValidationRule(str, Enum):
    """Data validation rule types."""
    LIST = "list"
    WHOLE_NUMBER = "whole"
    DECIMAL = "decimal"
    DATE = "date"
    TIME = "time"
    TEXT_LENGTH = "textLength"
    CUSTOM = "custom"


@dataclass
class ValidationResult:
    """Result of a validation operation."""
    is_valid: bool
    errors: List[str]
    warnings: List[str]

    def __bool__(self) -> bool:
        return self.is_valid

    def add_error(self, error: str):
        self.errors.append(error)
        self.is_valid = False

    def add_warning(self, warning: str):
        self.warnings.append(warning)


class ColumnSpec(BaseModel):
    """Specification for a worksheet column."""
    name: str
    data_type: DataType = DataType.TEXT
    description: str = ""
    formula: Optional[str] = None
    validation: Optional[Dict[str, Any]] = None
    conditional_formatting: Optional[List[Dict[str, Any]]] = None
    width: Optional[float] = None
    format_string: Optional[str] = None

    @field_validator('name')
    @classmethod
    def validate_name(cls, v: str) -> str:
        if not v or not v.strip():
            raise ValueError("Column name cannot be empty")
        # Excel column name restrictions
        if len(v) > 255:
            raise ValueError("Column name too long (max 255 characters)")
        # Check for invalid characters
        invalid_chars = ['[', ']', ':', '*', '?', '/', '\\', '\'']
        for char in invalid_chars:
            if char in v:
                raise ValueError(f"Column name contains invalid character: {char}")
        return v.strip()

    @field_validator('formula')
    @classmethod
    def validate_formula(cls, v: Optional[str]) -> Optional[str]:
        if v is not None:
            v = v.strip()
            if v and not v.startswith('='):
                # Auto-add equals sign
                v = '=' + v
        return v


class WorksheetSpec(BaseModel):
    """Specification for a worksheet."""
    name: str
    purpose: str = ""
    columns: List[ColumnSpec] = Field(default_factory=list)
    tables: List[Dict[str, Any]] = Field(default_factory=list)
    charts: List[Dict[str, Any]] = Field(default_factory=list)
    kpis: List[Dict[str, Any]] = Field(default_factory=list)
    freeze_pane: Optional[str] = None
    tab_color: Optional[str] = None
    protection: Optional[Dict[str, Any]] = None
    navigation_links: List[Dict[str, str]] = Field(default_factory=list)

    @field_validator('name')
    @classmethod
    def validate_name(cls, v: str) -> str:
        if not v or not v.strip():
            raise ValueError("Worksheet name cannot be empty")
        if len(v) > 31:
            raise ValueError("Worksheet name too long (max 31 characters)")
        invalid_chars = ['[', ']', ':', '*', '?', '/', '\\', '\'']
        for char in invalid_chars:
            if char in v:
                raise ValueError(f"Worksheet name contains invalid character: {char}")
        return v.strip()

    @model_validator(mode='after')
    def validate_columns_unique(self):
        names = [col.name for col in self.columns]
        if len(names) != len(set(names)):
            raise ValueError("Duplicate column names in worksheet")
        return self


class WorkbookSpec(BaseModel):
    """Complete workbook specification."""
    title: str
    description: str = ""
    worksheets: List[WorksheetSpec] = Field(default_factory=list)
    design_theme: str = "Modern Professional"
    currency: str = "USD"
    target_platform: str = "excel"  # excel or google_sheets
    sample_data_rows: int = 10
    user_instructions: str = ""
    metadata: Dict[str, Any] = Field(default_factory=dict)

    @field_validator('title')
    @classmethod
    def validate_title(cls, v: str) -> str:
        if not v or not v.strip():
            raise ValueError("Workbook title cannot be empty")
        if len(v) > 255:
            raise ValueError("Workbook title too long (max 255 characters)")
        return v.strip()

    @field_validator('currency')
    @classmethod
    def validate_currency(cls, v: str) -> str:
        # Basic ISO 4217 currency code validation
        if len(v) != 3:
            raise ValueError("Currency must be a 3-letter ISO code")
        return v.upper()

    @field_validator('target_platform')
    @classmethod
    def validate_platform(cls, v: str) -> str:
        if v.lower() not in ('excel', 'google_sheets'):
            raise ValueError("Target platform must be 'excel' or 'google_sheets'")
        return v.lower()

    @model_validator(mode='after')
    def validate_worksheets(self):
        if not self.worksheets:
            raise ValueError("Workbook must have at least one worksheet")

        names = [ws.name for ws in self.worksheets]
        if len(names) != len(set(names)):
            raise ValueError("Duplicate worksheet names")

        # Check total sheet limit
        if len(self.worksheets) > 20:
            raise ValueError("Too many worksheets (max 20)")

        return self


class FormulaValidator:
    """Validates Excel formulas for syntax and safety."""

    # Allowed Excel functions
    ALLOWED_FUNCTIONS = {
        # Math & Trig
        'SUM', 'SUMIF', 'SUMIFS', 'SUMPRODUCT', 'ROUND', 'ROUNDUP', 'ROUNDDOWN',
        'INT', 'MOD', 'ABS', 'POWER', 'SQRT', 'RAND', 'RANDBETWEEN',
        # Statistical
        'AVERAGE', 'AVERAGEIF', 'AVERAGEIFS', 'COUNT', 'COUNTA', 'COUNTIF',
        'COUNTIFS', 'COUNTBLANK', 'MIN', 'MAX', 'MEDIAN', 'MODE', 'STDEV',
        'STDEVP', 'VAR', 'VARP', 'PERCENTILE', 'QUARTILE', 'RANK',
        # Logical
        'IF', 'IFERROR', 'IFNA', 'IFS', 'AND', 'OR', 'NOT', 'TRUE', 'FALSE',
        'SWITCH', 'XOR',
        # Lookup & Reference
        'VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH', 'OFFSET', 'INDIRECT',
        'CHOOSE', 'ADDRESS', 'ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'AREAS',
        # Date & Time
        'TODAY', 'NOW', 'DATE', 'DATEVALUE', 'DAY', 'MONTH', 'YEAR', 'WEEKDAY',
        'EOMONTH', 'EDATE', 'DATEDIF', 'WORKDAY', 'NETWORKDAYS', 'TIME',
        'HOUR', 'MINUTE', 'SECOND',
        # Text
        'CONCAT', 'CONCATENATE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'TRIM',
        'UPPER', 'LOWER', 'PROPER', 'FIND', 'SEARCH', 'REPLACE', 'SUBSTITUTE',
        'TEXT', 'VALUE', 'TEXTJOIN', 'TEXTSPLIT', 'TEXTBEFORE', 'TEXTAFTER',
        # Information
        'ISBLANK', 'ISERROR', 'ISNA', 'ISNUMBER', 'ISTEXT', 'ISLOGICAL',
        'ISREF', 'ISFORMULA', 'TYPE', 'CELL', 'INFO',
        # Financial
        'PMT', 'PV', 'FV', 'NPV', 'IRR', 'RATE', 'NPER', 'SLN', 'DB', 'DDB',
        # Other
        'LET', 'LAMBDA', 'MAP', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE',
        'RANDARRAY', 'MAKEARRAY', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL',
    }

    # Dangerous functions that should be avoided
    DANGEROUS_FUNCTIONS = {
        'EVALUATE', 'EXECUTE', 'CALL', 'REGISTER', 'GET.WORKSPACE',
        'GET.DOCUMENT', 'GET.CELL', 'FILES', 'DIRECTORY',
    }

    @classmethod
    def validate_formula(cls, formula: str) -> ValidationResult:
        """
        Validate an Excel formula.
        Returns ValidationResult with errors and warnings.
        """
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        if not formula or not formula.strip():
            result.add_error("Formula is empty")
            return result

        formula = formula.strip()

        # Must start with =
        if not formula.startswith('='):
            result.add_warning("Formula should start with '='")
            formula = '=' + formula

        # Check for dangerous functions
        upper_formula = formula.upper()
        for dangerous in cls.DANGEROUS_FUNCTIONS:
            if dangerous in upper_formula:
                result.add_error(f"Dangerous function detected: {dangerous}")

        # Check for allowed functions (warning only)
        # Extract function names (simplified)
        func_pattern = r'\b([A-Z][A-Z0-9_.]+)\s*\('
        functions_used = re.findall(func_pattern, upper_formula)
        for func in functions_used:
            if func not in cls.ALLOWED_FUNCTIONS and func not in cls.DANGEROUS_FUNCTIONS:
                result.add_warning(f"Unrecognized function: {func} (may not be supported)")

        # Basic syntax checks
        if formula.count('(') != formula.count(')'):
            result.add_error("Mismatched parentheses")

        if formula.count('[') != formula.count(']'):
            result.add_error("Mismatched brackets")

        # Check for common errors
        if ';;' in formula:
            result.add_warning("Double semicolon detected (may be locale issue)")

        # Check for circular reference patterns (simplified)
        if re.search(r'[A-Z]+\d+:\s*[A-Z]+\d+', formula):
            result.add_warning("Range reference detected - verify no circular references")

        return result

    @classmethod
    def validate_formulas_batch(cls, formulas: Dict[str, str]) -> ValidationResult:
        """Validate multiple formulas at once."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        for cell, formula in formulas.items():
            cell_result = cls.validate_formula(formula)
            if not cell_result.is_valid:
                result.is_valid = False
                for error in cell_result.errors:
                    result.add_error(f"{cell}: {error}")
            for warning in cell_result.warnings:
                result.add_warning(f"{cell}: {warning}")

        return result


class WorkbookSpecValidator:
    """Validates complete workbook specifications."""

    @classmethod
    def validate_spec(cls, spec: WorkbookSpec) -> ValidationResult:
        """Validate a workbook specification."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        # Check worksheet names
        ws_names = [ws.name for ws in spec.worksheets]
        if len(ws_names) != len(set(ws_names)):
            result.add_error("Duplicate worksheet names found")

        # Validate each worksheet
        for ws in spec.worksheets:
            # Check column names
            col_names = [col.name for col in ws.columns]
            if len(col_names) != len(set(col_names)):
                result.add_error(f"Worksheet '{ws.name}': Duplicate column names")

            # Validate formulas in columns
            for col in ws.columns:
                if col.formula:
                    formula_result = FormulaValidator.validate_formula(col.formula)
                    if not formula_result.is_valid:
                        result.is_valid = False
                        for error in formula_result.errors:
                            result.add_error(f"Worksheet '{ws.name}', Column '{col.name}': {error}")
                    for warning in formula_result.warnings:
                        result.add_warning(f"Worksheet '{ws.name}', Column '{col.name}': {warning}")

            # Validate charts
            for chart in ws.charts:
                chart_result = cls._validate_chart_spec(chart, ws)
                if not chart_result.is_valid:
                    result.is_valid = False
                    for error in chart_result.errors:
                        result.add_error(f"Worksheet '{ws.name}', Chart: {error}")

            # Validate tables
            for table in ws.tables:
                table_result = cls._validate_table_spec(table, ws)
                if not table_result.is_valid:
                    result.is_valid = False
                    for error in table_result.errors:
                        result.add_error(f"Worksheet '{ws.name}', Table: {error}")

        # Cross-worksheet reference validation
        cls._validate_cross_references(spec, result)

        return result

    @classmethod
    def _validate_chart_spec(cls, chart: Dict[str, Any], ws: WorksheetSpec) -> ValidationResult:
        """Validate a chart specification."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        required_fields = ['type', 'title', 'data_range']
        for field in required_fields:
            if field not in chart:
                result.add_error(f"Missing required chart field: {field}")

        if 'type' in chart:
            try:
                ChartType(chart['type'].lower())
            except ValueError:
                result.add_error(f"Invalid chart type: {chart['type']}")

        if 'data_range' in chart:
            # Basic range format validation
            range_str = chart['data_range']
            if not re.match(r'^[A-Z]+\d+:[A-Z]+\d+$', range_str.replace('$', '')):
                result.add_warning(f"Chart data range format may be invalid: {range_str}")

        return result

    @classmethod
    def _validate_table_spec(cls, table: Dict[str, Any], ws: WorksheetSpec) -> ValidationResult:
        """Validate a table specification."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        if 'name' not in table:
            result.add_error("Table missing name")
        else:
            name = table['name']
            if not re.match(r'^[A-Za-z_][A-Za-z0-9_]*$', name):
                result.add_error(f"Invalid table name: {name} (must start with letter/underscore, only alphanumeric/underscore)")

        if 'range' not in table:
            result.add_error("Table missing range")
        else:
            range_str = table['range']
            if not re.match(r'^[A-Z]+\d+:[A-Z]+\d+$', range_str.replace('$', '')):
                result.add_warning(f"Table range format may be invalid: {range_str}")

        if 'columns' in table:
            col_names = [c.get('name', '') for c in table['columns']]
            if len(col_names) != len(set(col_names)):
                result.add_error("Duplicate column names in table")

        return result

    @classmethod
    def _validate_cross_references(cls, spec: WorkbookSpec, result: ValidationResult):
        """Validate cross-worksheet references."""
        ws_names = {ws.name for ws in spec.worksheets}

        for ws in spec.worksheets:
            for col in ws.columns:
                if col.formula:
                    # Find sheet references like 'Sheet2'!A1
                    sheet_refs = re.findall(r"'?([^'!]+)'?!", col.formula)
                    for ref in sheet_refs:
                        if ref not in ws_names:
                            result.add_warning(
                                f"Worksheet '{ws.name}', Column '{col.name}': "
                                f"References unknown sheet '{ref}'"
                            )


def validate_json_spec(json_data: Dict[str, Any]) -> ValidationResult:
    """Validate a JSON workbook specification."""
    result = ValidationResult(is_valid=True, errors=[], warnings=[])

    try:
        spec = WorkbookSpec(**json_data)
    except Exception as e:
        result.add_error(f"Invalid specification structure: {str(e)}")
        return result

    # Run detailed validation
    spec_result = WorkbookSpecValidator.validate_spec(spec)
    result.is_valid = spec_result.is_valid
    result.errors.extend(spec_result.errors)
    result.warnings.extend(spec_result.warnings)

    return result


def sanitize_sheet_name(name: str) -> str:
    """Sanitize a sheet name for Excel compatibility."""
    # Remove invalid characters
    invalid = ['[', ']', ':', '*', '?', '/', '\\', '\'']
    for char in invalid:
        name = name.replace(char, '')

    # Truncate to 31 characters
    if len(name) > 31:
        name = name[:31]

    # Ensure not empty
    if not name or name.isspace():
        name = "Sheet"

    return name.strip()


def validate_cell_reference(ref: str) -> bool:
    """Validate an Excel cell reference (e.g., A1, $A$1, A1:B10)."""
    # Simple validation
    pattern = r'^\$?[A-Z]{1,3}\$?\d{1,7}(:\$?[A-Z]{1,3}\$?\d{1,7})?$'
    return bool(re.match(pattern, ref, re.IGNORECASE))


def validate_range_reference(ref: str) -> bool:
    """Validate an Excel range reference."""
    return validate_cell_reference(ref)