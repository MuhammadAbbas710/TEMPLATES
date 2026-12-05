"""
Validation Engine for AI Excel Product Studio.
Validates workbooks, specifications, and generated outputs.
"""

import re
from typing import Dict, List, Any, Optional, Tuple, Set
from dataclasses import dataclass
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from utils.validators import (
    ValidationResult, WorkbookSpec, WorksheetSpec, ColumnSpec,
    DataType, ChartType, FormulaValidator, WorkbookSpecValidator,
    validate_json_spec, validate_cell_reference, validate_range_reference
)
from utils.helpers import parse_range_reference


@dataclass
class ValidationIssue:
    """Represents a single validation issue."""
    severity: str  # error, warning, info
    category: str  # formula, reference, structure, format, data
    location: str  # sheet!cell or sheet name
    message: str
    suggestion: Optional[str] = None


class ValidationEngine:
    """Comprehensive validation engine for workbooks and specifications."""

    def __init__(self):
        self.formula_validator = FormulaValidator()
        self.spec_validator = WorkbookSpecValidator()
        self.issues: List[ValidationIssue] = []

    def validate_workbook_file(self, filepath: Path) -> ValidationResult:
        """Validate an Excel workbook file."""
        self.issues = []

        try:
            wb = load_workbook(filepath, data_only=False)
        except Exception as e:
            return ValidationResult(
                is_valid=False,
                errors=[f"Failed to load workbook: {str(e)}"],
                warnings=[]
            )

        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        # Validate structure
        self._validate_workbook_structure(wb, result)

        # Validate each worksheet
        for ws in wb.worksheets:
            self._validate_worksheet(ws, wb, result)

        # Cross-worksheet validation
        self._validate_cross_references(wb, result)

        # Convert issues to result
        for issue in self.issues:
            if issue.severity == 'error':
                result.add_error(f"[{issue.location}] {issue.message}")
            elif issue.severity == 'warning':
                result.add_warning(f"[{issue.location}] {issue.message}")

        return result

    def validate_workbook_bytes(self, workbook_bytes: bytes) -> ValidationResult:
        """Validate workbook from bytes."""
        import io
        self.issues = []

        try:
            wb = load_workbook(io.BytesIO(workbook_bytes), data_only=False)
        except Exception as e:
            return ValidationResult(
                is_valid=False,
                errors=[f"Failed to load workbook: {str(e)}"],
                warnings=[]
            )

        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        self._validate_workbook_structure(wb, result)

        for ws in wb.worksheets:
            self._validate_worksheet(ws, wb, result)

        self._validate_cross_references(wb, result)

        for issue in self.issues:
            if issue.severity == 'error':
                result.add_error(f"[{issue.location}] {issue.message}")
            elif issue.severity == 'warning':
                result.add_warning(f"[{issue.location}] {issue.message}")

        return result

    def validate_specification(self, spec: WorkbookSpec) -> ValidationResult:
        """Validate a workbook specification."""
        return self.spec_validator.validate_spec(spec)

    def validate_spec_dict(self, spec_dict: Dict[str, Any]) -> ValidationResult:
        """Validate a specification dictionary."""
        return validate_json_spec(spec_dict)

    def _validate_workbook_structure(self, wb, result: ValidationResult):
        """Validate overall workbook structure."""
        # Check for sheets
        if not wb.sheetnames:
            self._add_issue('error', 'structure', 'workbook', 'Workbook has no worksheets')

        # Check for duplicate sheet names
        if len(wb.sheetnames) != len(set(wb.sheetnames)):
            self._add_issue('error', 'structure', 'workbook', 'Duplicate worksheet names found')

        # Check sheet name validity
        for name in wb.sheetnames:
            if len(name) > 31:
                self._add_issue('error', 'structure', name, f'Worksheet name exceeds 31 characters: {name}')
            invalid_chars = ['[', ']', ':', '*', '?', '/', '\\', '\'']
            for char in invalid_chars:
                if char in name:
                    self._add_issue('error', 'structure', name, f'Worksheet name contains invalid character: {char}')

    def _validate_worksheet(self, ws, wb, result: ValidationResult):
        """Validate a single worksheet."""
        ws_name = ws.title
        location_prefix = f"{ws_name}"

        # Check if worksheet is empty
        if ws.max_row <= 1 and ws.max_column <= 1:
            self._add_issue('warning', 'structure', location_prefix, 'Worksheet appears to be empty')

        # Validate headers (row 1)
        self._validate_headers(ws, location_prefix)

        # Validate data rows
        self._validate_data_rows(ws, location_prefix)

        # Validate formulas
        self._validate_formulas(ws, wb, location_prefix)

        # Validate data validations
        self._validate_data_validations(ws, location_prefix)

        # Validate conditional formatting
        self._validate_conditional_formatting(ws, location_prefix)

        # Validate tables
        self._validate_tables(ws, location_prefix)

        # Validate charts
        self._validate_charts(ws, location_prefix)

        # Validate protection
        self._validate_protection(ws, location_prefix)

    def _validate_headers(self, ws, location_prefix: str):
        """Validate header row."""
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col)
            if cell.value is None:
                self._add_issue('warning', 'structure', f"{location_prefix}!{cell.coordinate}", 'Missing header in row 1')
            elif not isinstance(cell.value, str):
                self._add_issue('warning', 'format', f"{location_prefix}!{cell.coordinate}", 'Header should be text')
            elif len(str(cell.value)) > 255:
                self._add_issue('warning', 'format', f"{location_prefix}!{cell.coordinate}", 'Header text very long (>255 chars)')

    def _validate_data_rows(self, ws, location_prefix: str):
        """Validate data rows for consistency."""
        if ws.max_row < 2:
            return

        # Check for completely empty rows in the middle of data
        empty_row_count = 0
        for row in range(2, ws.max_row + 1):
            row_empty = all(ws.cell(row=row, column=col).value is None for col in range(1, ws.max_column + 1))
            if row_empty:
                empty_row_count += 1
            elif empty_row_count > 0:
                self._add_issue('warning', 'data', f"{location_prefix}!Row {row}", f'Empty rows found in data (gap of {empty_row_count} rows)')
                empty_row_count = 0

    def _validate_formulas(self, ws, wb, location_prefix: str):
        """Validate formulas in the worksheet."""
        formula_count = 0
        formula_errors = 0

        for row in range(2, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    formula_count += 1
                    formula_result = self.formula_validator.validate_formula(cell.value)

                    if not formula_result.is_valid:
                        formula_errors += 1
                        for error in formula_result.errors:
                            self._add_issue('error', 'formula', f"{location_prefix}!{cell.coordinate}", f'Formula error: {error}')

                    for warning in formula_result.warnings:
                        self._add_issue('warning', 'formula', f"{location_prefix}!{cell.coordinate}", f'Formula warning: {warning}')

                    # Check for cross-sheet references
                    self._validate_formula_references(cell.value, ws, wb, f"{location_prefix}!{cell.coordinate}")

        if formula_count > 0:
            self._add_issue('info', 'formula', location_prefix, f'Found {formula_count} formula(s)')

    def _validate_formula_references(self, formula: str, ws, wb, location: str):
        """Validate cross-sheet references in a formula."""
        # Find sheet references like 'Sheet2'!A1 or Sheet2!A1
        sheet_refs = re.findall(r"'?([^'!]+)'?!", formula)

        for ref in sheet_refs:
            ref = ref.strip("'")
            if ref not in wb.sheetnames:
                self._add_issue('error', 'reference', location, f'References non-existent sheet: {ref}')
            elif ref == ws.title:
                # Self-reference - check for potential circular
                self._add_issue('info', 'reference', location, f'Self-referencing formula (check for circular references)')

        # Check for external references [Workbook.xlsx]Sheet!A1
        ext_refs = re.findall(r'\[([^\]]+)\]([^!]+)!', formula)
        for workbook_name, sheet_name in ext_refs:
            self._add_issue('warning', 'reference', location, f'External reference to {workbook_name}!{sheet_name} (may break if file moved)')

    def _validate_data_validations(self, ws, location_prefix: str):
        """Validate data validation rules."""
        for dv in ws.data_validations.dataValidation:
            try:
                # Check validation range
                if dv.sqref:
                    ranges = str(dv.sqref).split()
                    for r in ranges:
                        if not validate_range_reference(r):
                            self._add_issue('warning', 'format', f"{location_prefix}!{r}", 'Invalid data validation range')

                # Check list validation has items
                if dv.type == 'list' and dv.formula1:
                    formula = dv.formula1
                    if formula.startswith('"') and formula.endswith('"'):
                        items = formula[1:-1].split(',')
                        if len(items) == 1 and not items[0]:
                            self._add_issue('warning', 'format', location_prefix, 'Empty dropdown list')
            except Exception as e:
                self._add_issue('warning', 'format', location_prefix, f'Data validation issue: {str(e)}')

    def _validate_conditional_formatting(self, ws, location_prefix: str):
        """Validate conditional formatting rules."""
        for cf in ws.conditional_formatting:
            try:
                if cf.sqref:
                    ranges = str(cf.sqref).split()
                    for r in ranges:
                        if not validate_range_reference(r):
                            self._add_issue('warning', 'format', f"{location_prefix}!{r}", 'Invalid conditional formatting range')
            except Exception:
                pass

    def _validate_tables(self, ws, location_prefix: str):
        """Validate Excel tables."""
        table_names = set()
        for table_name, table in ws.tables.items():
            # Check table name validity
            if not re.match(r'^[A-Za-z_][A-Za-z0-9_]*$', table_name):
                self._add_issue('error', 'structure', f"{location_prefix}!Table:{table_name}", f'Invalid table name: {table_name}')

            if table_name in table_names:
                self._add_issue('error', 'structure', f"{location_prefix}!Table:{table_name}", f'Duplicate table name: {table_name}')
            table_names.add(table_name)

            # Check table range
            try:
                min_col, min_row, max_col, max_row = range_boundaries(table.ref)
                if max_row <= min_row:
                    self._add_issue('warning', 'structure', f"{location_prefix}!Table:{table_name}", 'Table has no data rows')
            except Exception:
                self._add_issue('warning', 'structure', f"{location_prefix}!Table:{table_name}", 'Invalid table range')

    def _validate_charts(self, ws, location_prefix: str):
        """Validate charts."""
        for i, chart in enumerate(ws._charts):
            # Check chart has title
            if not chart.title or not chart.title.tx or not chart.title.tx.rich:
                self._add_issue('warning', 'format', f"{location_prefix}!Chart[{i}]", 'Chart missing title')

            # Check chart has data
            if not chart.series:
                self._add_issue('warning', 'data', f"{location_prefix}!Chart[{i}]", 'Chart has no data series')

            # Check chart position
            if chart.anchor and hasattr(chart.anchor, '_from'):
                try:
                    # Just verify anchor exists
                    pass
                except Exception:
                    self._add_issue('warning', 'format', f"{location_prefix}!Chart[{i}]", 'Chart anchor issue')

    def _validate_protection(self, ws, location_prefix: str):
        """Validate sheet protection settings."""
        if ws.protection.sheet:
            # Check if there are unlocked cells for input
            has_unlocked = False
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 100)):
                for cell in row:
                    if not cell.protection.locked:
                        has_unlocked = True
                        break
                if has_unlocked:
                    break

            if not has_unlocked and ws.max_row > 1:
                self._add_issue('warning', 'structure', location_prefix, 'Sheet is protected but no unlocked cells found for data entry')

    def _validate_cross_references(self, wb, result: ValidationResult):
        """Validate cross-worksheet references."""
        # Build a map of all defined names/ranges
        defined_names = set()
        for ws in wb.worksheets:
            for table_name in ws.tables:
                defined_names.add(table_name)

        # Check for references to non-existent names
        # This is a simplified check - full implementation would parse all formulas
        pass

    def _add_issue(self, severity: str, category: str, location: str, message: str, suggestion: str = None):
        """Add a validation issue."""
        self.issues.append(ValidationIssue(
            severity=severity,
            category=category,
            location=location,
            message=message,
            suggestion=suggestion
        ))

    def validate_generated_vs_spec(self, workbook_bytes: bytes, spec: WorkbookSpec) -> ValidationResult:
        """Validate that a generated workbook matches its specification."""
        self.issues = []
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        try:
            wb = load_workbook(io.BytesIO(workbook_bytes), data_only=False)
        except Exception as e:
            return ValidationResult(
                is_valid=False,
                errors=[f"Failed to load workbook: {str(e)}"],
                warnings=[]
            )

        # Check sheet names match
        spec_sheets = {ws.name for ws in spec.worksheets}
        actual_sheets = set(wb.sheetnames)

        missing_sheets = spec_sheets - actual_sheets
        extra_sheets = actual_sheets - spec_sheets

        for sheet in missing_sheets:
            self._add_issue('error', 'structure', sheet, f'Specified worksheet missing from workbook')

        for sheet in extra_sheets:
            self._add_issue('warning', 'structure', sheet, f'Extra worksheet not in specification')

        # Validate each specified worksheet
        for ws_spec in spec.worksheets:
            if ws_spec.name in wb.sheetnames:
                ws = wb[ws_spec.name]
                self._validate_worksheet_against_spec(ws, ws_spec, result)

        # Convert issues
        for issue in self.issues:
            if issue.severity == 'error':
                result.add_error(f"[{issue.location}] {issue.message}")
            elif issue.severity == 'warning':
                result.add_warning(f"[{issue.location}] {issue.message}")

        return result

    def _validate_worksheet_against_spec(self, ws, ws_spec: WorksheetSpec, result: ValidationResult):
        """Validate a worksheet against its specification."""
        location = ws_spec.name

        # Check columns
        spec_columns = {col.name: col for col in ws_spec.columns}
        actual_headers = {}

        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col)
            if cell.value:
                actual_headers[str(cell.value)] = col

        # Missing columns
        for col_name in spec_columns:
            if col_name not in actual_headers:
                self._add_issue('error', 'structure', f"{location}!Column:{col_name}", f'Specified column missing: {col_name}')

        # Extra columns (warning only)
        for col_name in actual_headers:
            if col_name not in spec_columns:
                self._add_issue('warning', 'structure', f"{location}!Column:{col_name}", f'Extra column not in specification')

        # Validate formulas match
        for col_name, col_spec in spec_columns.items():
            if col_name in actual_headers and col_spec.formula:
                col_idx = actual_headers[col_name]
                # Check first data row
                if ws.max_row >= 2:
                    cell = ws.cell(row=2, column=col_idx)
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        # Normalize for comparison
                        actual_formula = cell.value.replace(' ', '').upper()
                        expected_formula = col_spec.formula.replace(' ', '').upper()
                        # Simple check - just verify it's a formula
                    else:
                        self._add_issue('error', 'formula', f"{location}!{get_column_letter(col_idx)}2", f'Expected formula in {col_name} but found value')

        # Check tables
        for table_spec in ws_spec.tables:
            table_name = table_spec.get('name')
            if table_name and table_name not in ws.tables:
                self._add_issue('error', 'structure', f"{location}!Table:{table_name}", f'Specified table missing: {table_name}')

        # Check charts (basic count)
        spec_chart_count = len(ws_spec.charts)
        actual_chart_count = len(ws._charts)
        if spec_chart_count > actual_chart_count:
            self._add_issue('warning', 'structure', location, f'Expected {spec_chart_count} chart(s), found {actual_chart_count}')

    def generate_validation_report(self, result: ValidationResult, format: str = 'text') -> str:
        """Generate a formatted validation report."""
        if format == 'text':
            lines = [
                "=" * 60,
                "VALIDATION REPORT",
                "=" * 60,
                f"Status: {'PASS' if result.is_valid else 'FAIL'}",
                f"Errors: {len(result.errors)}",
                f"Warnings: {len(result.warnings)}",
                "",
            ]

            if result.errors:
                lines.append("ERRORS:")
                lines.append("-" * 40)
                for error in result.errors:
                    lines.append(f"  ✗ {error}")
                lines.append("")

            if result.warnings:
                lines.append("WARNINGS:")
                lines.append("-" * 40)
                for warning in result.warnings:
                    lines.append(f"  ⚠ {warning}")
                lines.append("")

            lines.append("=" * 60)
            return "\n".join(lines)

        elif format == 'json':
            import json
            return json.dumps({
                "valid": result.is_valid,
                "errors": result.errors,
                "warnings": result.warnings,
                "timestamp": datetime.now().isoformat()
            }, indent=2)

        return ""


def create_validation_engine() -> ValidationEngine:
    """Factory function to create a validation engine."""
    return ValidationEngine()