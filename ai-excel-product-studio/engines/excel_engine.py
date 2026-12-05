"""
Excel Engine for AI Excel Product Studio.
Generates actual Excel workbooks from specifications using OpenPyXL.
"""

import os
import json
import logging
from typing import Dict, Any, List, Optional, Union, Tuple
from pathlib import Path
from copy import deepcopy
from datetime import datetime, date

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers,
    Protection, Color
)
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries
from openpyxl.chart import (
    BarChart, LineChart, PieChart, DoughnutChart, AreaChart,
    ScatterChart, RadarChart, Reference, Series
)
from openpyxl.chart.axis import DateAxis
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import (
    CellIsRule, FormulaRule, ColorScaleRule, DataBarRule
)
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.hyperlink import Hyperlink

import pandas as pd

from config import get_config, get_theme, CHART_PALETTES
from utils.validators import (
    WorkbookSpec, WorksheetSpec, ColumnSpec, DataType, ChartType,
    ValidationResult, FormulaValidator
)
from utils.helpers import (
    parse_range_reference, rgb_to_hex, hex_to_rgb,
    apply_style_to_cell, create_style_dict
)
from utils.security import TempFileManager


logger = logging.getLogger(__name__)


class ExcelEngine:
    """Main engine for generating Excel workbooks from specifications."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.workbook: Optional[Workbook] = None
        self.spec: Optional[WorkbookSpec] = None
        self.theme: Dict[str, Any] = {}
        self.palette: List[str] = []
        self._sheet_map: Dict[str, Worksheet] = {}
        self._table_names: set = set()
        self._validation_errors: List[str] = []

    def generate_workbook(self, spec: WorkbookSpec) -> ValidationResult:
        """
        Generate a complete Excel workbook from a specification.
        Returns ValidationResult with the workbook in data['workbook'] if successful.
        """
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        try:
            self.spec = spec
            self.workbook = Workbook()
            self._sheet_map = {}
            self._table_names = set()
            self._validation_errors = []

            # Load theme
            self.theme = get_theme(spec.design_theme)
            self.palette = CHART_PALETTES.get(spec.design_theme, CHART_PALETTES["Modern Professional"])

            # Remove default sheet
            default_sheet = self.workbook.active
            self.workbook.remove(default_sheet)

            # Create worksheets
            for i, ws_spec in enumerate(spec.worksheets):
                ws = self.workbook.create_sheet(title=ws_spec.name, index=i)
                self._sheet_map[ws_spec.name] = ws
                self._create_worksheet(ws, ws_spec, spec)

            # Add workbook-level properties
            self._apply_workbook_properties(spec)

            # Validate generated workbook
            validation_result = self._validate_generated_workbook()
            result.errors.extend(validation_result.errors)
            result.warnings.extend(validation_result.warnings)
            result.is_valid = result.is_valid and validation_result.is_valid

            if result.is_valid:
                result.data = {"workbook": self.workbook}

        except Exception as e:
            logger.exception("Workbook generation failed")
            result.is_valid = False
            result.errors.append(f"Generation failed: {str(e)}")

        return result

    def _apply_workbook_properties(self, spec: WorkbookSpec):
        """Apply workbook-level properties."""
        self.workbook.properties.title = spec.title
        self.workbook.properties.subject = spec.description
        self.workbook.properties.creator = "AI Excel Product Studio"
        self.workbook.properties.created = datetime.now()
        self.workbook.properties.modified = datetime.now()
        self.workbook.properties.category = "Generated Workbook"
        self.workbook.properties.keywords = f"AI, Excel, {spec.design_theme}, {spec.currency}"

    def _create_worksheet(self, ws: Worksheet, ws_spec: WorksheetSpec, wb_spec: WorkbookSpec):
        """Create a single worksheet from its specification."""
        # Set tab color
        if ws_spec.tab_color:
            ws.sheet_properties.tabColor = ws_spec.tab_color

        # Set freeze panes
        if ws_spec.freeze_pane:
            ws.freeze_panes = ws_spec.freeze_pane

        # Write headers and set up columns
        self._write_headers(ws, ws_spec)

        # Write sample data
        if wb_spec.sample_data_rows > 0:
            self._write_sample_data(ws, ws_spec, wb_spec)

        # Apply column widths
        self._apply_column_widths(ws, ws_spec)

        # Create tables
        for table_spec in ws_spec.tables:
            self._create_table(ws, table_spec, ws_spec)

        # Apply data validation
        self._apply_data_validation(ws, ws_spec)

        # Apply conditional formatting
        self._apply_conditional_formatting(ws, ws_spec)

        # Create charts
        for chart_spec in ws_spec.charts:
            self._create_chart(ws, chart_spec, ws_spec)

        # Apply protection
        if ws_spec.protection:
            self._apply_protection(ws, ws_spec.protection)

        # Add navigation links
        for nav in ws_spec.navigation_links:
            self._add_navigation_link(ws, nav, ws_spec)

    def _write_headers(self, ws: Worksheet, ws_spec: WorksheetSpec):
        """Write column headers with styling."""
        header_style = create_style_dict(
            font_name=self.theme.get("header_font", "Calibri"),
            font_size=11,
            bold=True,
            color=self.theme.get("surface", "FFFFFF"),
            bg_color=self.theme.get("primary", "1e3a5f").lstrip("#"),
            alignment="center",
            border=True,
        )

        for col_idx, col_spec in enumerate(ws_spec.columns, 1):
            cell = ws.cell(row=1, column=col_idx, value=col_spec.name)
            apply_style_to_cell(ws, cell.coordinate, header_style)

            # Add comment with description if provided
            if col_spec.description:
                from openpyxl.comments import Comment
                cell.comment = Comment(col_spec.description, "AI Excel Product Studio")

    def _write_sample_data(self, ws: Worksheet, ws_spec: WorksheetSpec, wb_spec: WorkbookSpec):
        """Write sample data rows."""
        num_rows = min(wb_spec.sample_data_rows, 50)  # Cap at 50 rows

        for row_idx in range(2, num_rows + 2):
            for col_idx, col_spec in enumerate(ws_spec.columns, 1):
                cell = ws.cell(row=row_idx, column=col_idx)

                if col_spec.formula:
                    # Write formula - adjust row references
                    formula = self._adjust_formula_for_row(col_spec.formula, row_idx)
                    cell.value = formula
                else:
                    # Generate sample value based on data type
                    value = self._generate_sample_value(col_spec, row_idx - 1, ws_spec, wb_spec)
                    cell.value = value

                # Apply cell formatting
                self._apply_cell_format(cell, col_spec)

    def _generate_sample_value(self, col_spec: ColumnSpec, row_num: int, ws_spec: WorksheetSpec, wb_spec: WorkbookSpec) -> Any:
        """Generate a realistic sample value for a column."""
        import random
        from datetime import timedelta

        dt = col_spec.data_type

        if dt == DataType.TEXT:
            if "name" in col_spec.name.lower():
                first_names = ["John", "Jane", "Michael", "Sarah", "David", "Lisa", "Robert", "Emily"]
                last_names = ["Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis"]
                return f"{random.choice(first_names)} {random.choice(last_names)}"
            elif "description" in col_spec.name.lower() or "notes" in col_spec.name.lower():
                return f"Sample description for row {row_num + 1}"
            elif "email" in col_spec.name.lower():
                return f"user{row_num + 1}@example.com"
            elif "sku" in col_spec.name.lower() or "id" in col_spec.name.lower():
                return f"SKU-{1000 + row_num}"
            return f"Item {row_num + 1}"

        elif dt == DataType.NUMBER:
            if "quantity" in col_spec.name.lower() or "qty" in col_spec.name.lower():
                return random.randint(1, 100)
            elif "price" in col_spec.name.lower() or "cost" in col_spec.name.lower() or "amount" in col_spec.name.lower():
                return round(random.uniform(10, 1000), 2)
            elif "rate" in col_spec.name.lower() or "percent" in col_spec.name.lower():
                return round(random.uniform(0.01, 0.5), 4)
            return random.randint(1, 1000)

        elif dt == DataType.CURRENCY:
            if "budget" in col_spec.name.lower():
                return round(random.uniform(1000, 50000), 2)
            elif "price" in col_spec.name.lower() or "cost" in col_spec.name.lower() or "amount" in col_spec.name.lower():
                return round(random.uniform(10, 5000), 2)
            elif "salary" in col_spec.name.lower() or "income" in col_spec.name.lower():
                return round(random.uniform(3000, 15000), 2)
            return round(random.uniform(100, 10000), 2)

        elif dt == DataType.PERCENTAGE:
            if "progress" in col_spec.name.lower():
                return round(random.uniform(0, 1), 2)
            elif "probability" in col_spec.name.lower():
                return round(random.uniform(0.1, 0.9), 2)
            return round(random.uniform(0, 1), 2)

        elif dt == DataType.DATE:
            start_date = date(2024, 1, 1)
            return start_date + timedelta(days=random.randint(0, 365))

        elif dt == DataType.DATETIME:
            start_date = datetime(2024, 1, 1, 9, 0)
            return start_date + timedelta(days=random.randint(0, 365), hours=random.randint(0, 23))

        elif dt == DataType.BOOLEAN:
            return random.choice([True, False])

        elif dt == DataType.DROPDOWN:
            if col_spec.validation and col_spec.validation.get("options"):
                return random.choice(col_spec.validation["options"])
            return "Option 1"

        return ""

    def _apply_cell_format(self, cell, col_spec: ColumnSpec):
        """Apply formatting to a cell based on column specification."""
        fmt = col_spec.format_string
        dt = col_spec.data_type

        if dt == DataType.CURRENCY:
            cell.number_format = fmt or '#,##0.00'
        elif dt == DataType.PERCENTAGE:
            cell.number_format = fmt or '0.00%'
        elif dt == DataType.DATE:
            cell.number_format = fmt or 'YYYY-MM-DD'
        elif dt == DataType.DATETIME:
            cell.number_format = fmt or 'YYYY-MM-DD HH:MM'
        elif dt == DataType.NUMBER:
            cell.number_format = fmt or '#,##0.00'
        elif fmt:
            cell.number_format = fmt

        # Apply alignment
        if dt in (DataType.NUMBER, DataType.CURRENCY, DataType.PERCENTAGE):
            cell.alignment = Alignment(horizontal='right', vertical='center')
        elif dt in (DataType.DATE, DataType.DATETIME):
            cell.alignment = Alignment(horizontal='center', vertical='center')
        else:
            cell.alignment = Alignment(horizontal='left', vertical='center')

        # Apply border
        thin_border = Border(
            left=Side(style='thin', color='CCCCCC'),
            right=Side(style='thin', color='CCCCCC'),
            top=Side(style='thin', color='CCCCCC'),
            bottom=Side(style='thin', color='CCCCCC'),
        )
        cell.border = thin_border

    def _adjust_formula_for_row(self, formula: str, row: int) -> str:
        """Adjust formula row references for a specific row."""
        # Simple approach: replace row numbers in references
        # This is a basic implementation - a full formula parser would be better
        import re

        def replace_row(match):
            col = match.group(1)
            return f"{col}{row}"

        # Replace patterns like A1, $A$1, A$1, $A1
        pattern = r'(\$?[A-Z]{1,3})\$?\d+'
        adjusted = re.sub(pattern, replace_row, formula)

        return adjusted

    def _apply_column_widths(self, ws: Worksheet, ws_spec: WorksheetSpec):
        """Apply column widths from specification."""
        for col_idx, col_spec in enumerate(ws_spec.columns, 1):
            if col_spec.width:
                ws.column_dimensions[get_column_letter(col_idx)].width = col_spec.width
            else:
                # Auto-width based on header
                header_len = len(col_spec.name)
                ws.column_dimensions[get_column_letter(col_idx)].width = max(12, min(header_len + 4, 50))

    def _create_table(self, ws: Worksheet, table_spec: Dict[str, Any], ws_spec: WorksheetSpec):
        """Create an Excel table."""
        table_name = table_spec.get('name')
        if not table_name:
            return

        # Sanitize table name
        table_name = table_name.replace(' ', '_').replace('-', '_')
        if table_name in self._table_names:
            base = table_name
            counter = 1
            while f"{base}_{counter}" in self._table_names:
                counter += 1
            table_name = f"{base}_{counter}"

        self._table_names.add(table_name)

        # Determine range
        table_range = table_spec.get('range')
        if not table_range:
            # Calculate from columns
            num_cols = len(ws_spec.columns)
            num_rows = self.config.max_upload_size_mb  # placeholder
            table_range = f"A1:{get_column_letter(num_cols)}{num_rows + 1}"

        try:
            table = Table(displayName=table_name, ref=table_range)

            # Apply style
            style_name = table_spec.get('style', 'TableStyleMedium2')
            table.tableStyleInfo = TableStyleInfo(
                name=style_name,
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )

            ws.add_table(table)
        except Exception as e:
            logger.warning(f"Failed to create table {table_name}: {e}")

    def _apply_data_validation(self, ws: Worksheet, ws_spec: WorksheetSpec):
        """Apply data validation rules."""
        for col_idx, col_spec in enumerate(ws_spec.columns, 1):
            if not col_spec.validation:
                continue

            val = col_spec.validation
            val_type = val.get('type', 'list')

            # Determine range (all data rows)
            max_row = ws.max_row if ws.max_row > 1 else 100
            col_letter = get_column_letter(col_idx)
            val_range = f"{col_letter}2:{col_letter}{max_row}"

            try:
                if val_type == 'list' and 'options' in val:
                    dv = DataValidation(
                        type="list",
                        formula1=f'"{",".join(val["options"])}"',
                        allow_blank=True,
                    )
                elif val_type == 'whole':
                    dv = DataValidation(
                        type="whole",
                        operator=val.get('operator', 'between'),
                        formula1=str(val.get('min', 0)),
                        formula2=str(val.get('max', 1000)),
                        allow_blank=True,
                    )
                elif val_type == 'decimal':
                    dv = DataValidation(
                        type="decimal",
                        operator=val.get('operator', 'between'),
                        formula1=str(val.get('min', 0)),
                        formula2=str(val.get('max', 1)),
                        allow_blank=True,
                    )
                elif val_type == 'date':
                    dv = DataValidation(
                        type="date",
                        operator=val.get('operator', 'between'),
                        formula1=val.get('min', '2020-01-01'),
                        formula2=val.get('max', '2030-12-31'),
                        allow_blank=True,
                    )
                elif val_type == 'textLength':
                    dv = DataValidation(
                        type="textLength",
                        operator=val.get('operator', 'lessThanOrEqual'),
                        formula1=str(val.get('max', 255)),
                        allow_blank=True,
                    )
                elif val_type == 'custom' and 'formula' in val:
                    dv = DataValidation(
                        type="custom",
                        formula1=val['formula'],
                        allow_blank=True,
                    )
                else:
                    continue

                # Set error/message
                if 'error_title' in val:
                    dv.errorTitle = val['error_title']
                if 'error_message' in val:
                    dv.error = val['error_message']
                if 'prompt_title' in val:
                    dv.promptTitle = val['prompt_title']
                if 'prompt_message' in val:
                    dv.prompt = val['prompt_message']

                ws.add_data_validation(dv)
                dv.add(val_range)

            except Exception as e:
                logger.warning(f"Failed to add data validation for {col_spec.name}: {e}")

    def _apply_conditional_formatting(self, ws: Worksheet, ws_spec: WorksheetSpec):
        """Apply conditional formatting rules."""
        for col_idx, col_spec in enumerate(ws_spec.columns, 1):
            if not col_spec.conditional_formatting:
                continue

            col_letter = get_column_letter(col_idx)
            max_row = ws.max_row if ws.max_row > 1 else 100
            cf_range = f"{col_letter}2:{col_letter}{max_row}"

            for cf in col_spec.conditional_formatting:
                try:
                    cf_type = cf.get('type', 'cell_value')

                    if cf_type == 'cell_value':
                        rule = CellIsRule(
                            operator=cf.get('operator', 'equal'),
                            formula=[cf.get('value', '')],
                            fill=PatternFill(
                                start_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                                end_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                                fill_type='solid',
                            ),
                            font=Font(
                                color=cf.get('format', {}).get('font', {}).get('color', '9C0006').lstrip('#'),
                                bold=cf.get('format', {}).get('font', {}).get('bold', False),
                            ) if cf.get('format', {}).get('font') else None,
                        )
                    elif cf_type == 'formula':
                        rule = FormulaRule(
                            formula=[cf.get('formula', '')],
                            fill=PatternFill(
                                start_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                                end_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                                fill_type='solid',
                            ),
                            font=Font(
                                color=cf.get('format', {}).get('font', {}).get('color', '9C0006').lstrip('#'),
                                bold=cf.get('format', {}).get('font', {}).get('bold', False),
                            ) if cf.get('format', {}).get('font') else None,
                        )
                    elif cf_type == 'color_scale':
                        rule = ColorScaleRule(
                            start_type='min',
                            start_color=cf.get('min_color', 'FF0000'),
                            mid_type='percentile',
                            mid_value=50,
                            mid_color=cf.get('mid_color', 'FFFF00'),
                            end_type='max',
                            end_color=cf.get('max_color', '00FF00'),
                        )
                    elif cf_type == 'data_bar':
                        rule = DataBarRule(
                            start_type='min',
                            end_type='max',
                            color=cf.get('color', '638EC6'),
                            showValue=cf.get('show_value', True),
                        )
                    else:
                        continue

                    ws.conditional_formatting.add(cf_range, rule)

                except Exception as e:
                    logger.warning(f"Failed to add conditional formatting for {col_spec.name}: {e}")

        # Also apply worksheet-level conditional formatting
        for cf in ws_spec.conditional_formatting if hasattr(ws_spec, 'conditional_formatting') else []:
            try:
                cf_range = cf.get('range', 'A1:Z100')
                cf_type = cf.get('type', 'cell_value')

                if cf_type == 'cell_value':
                    rule = CellIsRule(
                        operator=cf.get('operator', 'equal'),
                        formula=[cf.get('value', '')],
                        fill=PatternFill(
                            start_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                            end_color=cf.get('format', {}).get('fill', {}).get('color', 'FFC7CE').lstrip('#'),
                            fill_type='solid',
                        ),
                        font=Font(
                            color=cf.get('format', {}).get('font', {}).get('color', '9C0006').lstrip('#'),
                            bold=cf.get('format', {}).get('font', {}).get('bold', False),
                        ) if cf.get('format', {}).get('font') else None,
                    )
                    ws.conditional_formatting.add(cf_range, rule)
            except Exception as e:
                logger.warning(f"Failed to add worksheet-level conditional formatting: {e}")

    def _create_chart(self, ws: Worksheet, chart_spec: Dict[str, Any], ws_spec: WorksheetSpec):
        """Create a chart in the worksheet."""
        chart_type = chart_spec.get('type', 'column').lower()
        title = chart_spec.get('title', 'Chart')
        data_range = chart_spec.get('data_range', 'A1:B10')
        position = chart_spec.get('position', 'F2')

        try:
            # Create chart object
            if chart_type == 'bar':
                chart = BarChart()
            elif chart_type == 'column':
                chart = BarChart()
                chart.type = "col"
            elif chart_type == 'line':
                chart = LineChart()
            elif chart_type == 'pie':
                chart = PieChart()
            elif chart_type == 'doughnut':
                chart = DoughnutChart()
            elif chart_type == 'area':
                chart = AreaChart()
            elif chart_type == 'scatter':
                chart = ScatterChart()
            elif chart_type == 'radar':
                chart = RadarChart()
            else:
                chart = BarChart()

            chart.title = title
            chart.style = 2

            # Parse data range
            try:
                min_col, min_row, max_col, max_row = range_boundaries(data_range)
            except Exception:
                # Fallback
                min_col, min_row, max_col, max_row = 1, 1, 2, 10

            # Get category and value ranges
            cat_range_spec = chart_spec.get('category_range', f"{get_column_letter(min_col)}{min_row+1}:{get_column_letter(min_col)}{max_row}")
            val_range_spec = chart_spec.get('value_range', f"{get_column_letter(min_col+1)}{min_row+1}:{get_column_letter(max_col)}{max_row}")

            try:
                cats = Reference(ws, range_string=cat_range_spec)
                data = Reference(ws, range_string=val_range_spec)

                if chart_type in ('pie', 'doughnut'):
                    chart.add_data(data, titles_from_data=True)
                    chart.set_categories(cats)
                else:
                    chart.add_data(data, titles_from_data=True)
                    chart.set_categories(cats)

                    # Style series
                    for i, series in enumerate(chart.series):
                        if i < len(self.palette):
                            series.graphicalProperties.solidFill = self.palette[i]
                            series.graphicalProperties.line.solidFill = self.palette[i]

            except Exception as e:
                logger.warning(f"Failed to set chart data references: {e}")

            # Set axis titles
            if chart_spec.get('x_axis_title'):
                chart.x_axis.title = chart_spec['x_axis_title']
            if chart_spec.get('y_axis_title'):
                chart.y_axis.title = chart_spec['y_axis_title']

            # Add data labels if requested
            if chart_spec.get('data_labels', False):
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True

            # Add chart to worksheet
            ws.add_chart(chart, position)

        except Exception as e:
            logger.warning(f"Failed to create chart {title}: {e}")

    def _apply_protection(self, ws: Worksheet, protection_spec: Dict[str, Any]):
        """Apply worksheet protection."""
        password = protection_spec.get('password', '')
        ws.protection.sheet = True
        if password:
            ws.protection.password = password

        # Configure protection options
        ws.protection.formatCells = protection_spec.get('format_cells', False)
        ws.protection.formatColumns = protection_spec.get('format_columns', False)
        ws.protection.formatRows = protection_spec.get('format_rows', False)
        ws.protection.insertColumns = protection_spec.get('insert_columns', False)
        ws.protection.insertRows = protection_spec.get('insert_rows', False)
        ws.protection.deleteColumns = protection_spec.get('delete_columns', False)
        ws.protection.deleteRows = protection_spec.get('delete_rows', False)
        ws.protection.sort = protection_spec.get('sort', False)
        ws.protection.autoFilter = protection_spec.get('auto_filter', False)
        ws.protection.pivotTables = protection_spec.get('pivot_tables', False)
        ws.protection.objects = protection_spec.get('objects', False)
        ws.protection.scenarios = protection_spec.get('scenarios', False)

        # Unlock input cells (cells without formulas)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    cell.protection = Protection(locked=True, hidden=False)
                else:
                    cell.protection = Protection(locked=False, hidden=False)

    def _add_navigation_link(self, ws: Worksheet, nav: Dict[str, Any], ws_spec: WorksheetSpec):
        """Add a hyperlink for navigation."""
        target = nav.get('target', '')
        label = nav.get('label', target)
        cell_ref = nav.get('cell', 'A1')

        if target in self._sheet_map:
            try:
                cell = ws[cell_ref]
                cell.hyperlink = Hyperlink(
                    ref=cell_ref,
                    location=f"'{target}'!A1",
                    display=label,
                )
                cell.font = Font(color="0563C1", underline="single")
            except Exception as e:
                logger.warning(f"Failed to add navigation link: {e}")

    def _validate_generated_workbook(self) -> ValidationResult:
        """Validate the generated workbook for common issues."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        if not self.workbook:
            result.add_error("No workbook generated")
            return result

        # Check for duplicate sheet names
        sheet_names = self.workbook.sheetnames
        if len(sheet_names) != len(set(sheet_names)):
            result.add_error("Duplicate worksheet names found")

        # Check each worksheet
        for ws in self.workbook.worksheets:
            # Check for empty worksheets
            if ws.max_row <= 1 and ws.max_column <= 1:
                result.add_warning(f"Worksheet '{ws.title}' appears to be empty")

            # Check for broken formulas (basic check)
            for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 50)):
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        # Check for obvious errors
                        if 'REF!' in cell.value or '#NAME?' in cell.value:
                            result.add_warning(f"Potential formula error in {ws.title}!{cell.coordinate}: {cell.value}")

        # Check table names
        for ws in self.workbook.worksheets:
            for table in ws.tables.values():
                if table.name in self._table_names:
                    pass  # Already tracked
                else:
                    result.add_warning(f"Table '{table.name}' not tracked in engine")

        return result

    def save_workbook(self, filepath: Union[str, Path]) -> bool:
        """Save the workbook to a file."""
        if not self.workbook:
            return False

        try:
            self.workbook.save(filepath)
            return True
        except Exception as e:
            logger.error(f"Failed to save workbook: {e}")
            return False

    def get_workbook_bytes(self) -> bytes:
        """Get the workbook as bytes for download."""
        if not self.workbook:
            return b""

        from io import BytesIO
        buffer = BytesIO()
        self.workbook.save(buffer)
        buffer.seek(0)
        return buffer.read()


class WorkbookEditor:
    """Engine for editing existing workbooks."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.workbook: Optional[Workbook] = None
        self.original_workbook: Optional[Workbook] = None
        self.filepath: Optional[Path] = None
        self._backup: Optional[bytes] = None

    def load_workbook(self, filepath: Union[str, Path, bytes]) -> ValidationResult:
        """Load an existing workbook for editing."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        try:
            if isinstance(filepath, bytes):
                from io import BytesIO
                self.workbook = load_workbook(BytesIO(filepath), keep_vba=False)
            else:
                self.filepath = Path(filepath)
                self.workbook = load_workbook(self.filepath, keep_vba=False)

            # Create backup
            from io import BytesIO
            buffer = BytesIO()
            self.workbook.save(buffer)
            self._backup = buffer.getvalue()

            result.data = {
                "worksheets": self.workbook.sheetnames,
                "sheet_count": len(self.workbook.sheetnames),
            }

        except Exception as e:
            result.is_valid = False
            result.errors.append(f"Failed to load workbook: {str(e)}")

        return result

    def get_workbook_info(self) -> Dict[str, Any]:
        """Get information about the loaded workbook."""
        if not self.workbook:
            return {}

        info = {
            "filename": self.filepath.name if self.filepath else "unknown.xlsx",
            "worksheets": [],
            "total_formulas": 0,
            "total_charts": 0,
            "total_tables": 0,
        }

        for ws in self.workbook.worksheets:
            ws_info = {
                "name": ws.title,
                "dimensions": ws.dimensions,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
                "tables": [t.name for t in ws.tables.values()],
                "charts": len(ws._charts),
                "formulas": 0,
            }

            # Count formulas
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        ws_info["formulas"] += 1

            info["total_formulas"] += ws_info["formulas"]
            info["total_charts"] += ws_info["charts"]
            info["total_tables"] += len(ws_info["tables"])
            info["worksheets"].append(ws_info)

        return info

    def apply_editing_plan(self, operations: List[Dict[str, Any]]) -> ValidationResult:
        """Apply an editing plan to the workbook."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        if not self.workbook:
            result.add_error("No workbook loaded")
            return result

        for op in operations:
            try:
                op_result = self._apply_operation(op)
                if not op_result.is_valid:
                    result.is_valid = False
                    result.errors.extend(op_result.errors)
                result.warnings.extend(op_result.warnings)
            except Exception as e:
                result.is_valid = False
                result.errors.append(f"Operation failed: {op.get('operation', 'unknown')}: {str(e)}")

        return result

    def _apply_operation(self, op: Dict[str, Any]) -> ValidationResult:
        """Apply a single editing operation."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])
        operation = op.get('operation')
        target = op.get('target')
        details = op.get('details', {})

        if operation == 'add_worksheet':
            ws = self.workbook.create_sheet(title=details.get('name', 'New Sheet'))
            # Apply basic structure from details
            if 'columns' in details:
                for col_idx, col in enumerate(details['columns'], 1):
                    ws.cell(row=1, column=col_idx, value=col.get('name', f'Column {col_idx}'))

        elif operation == 'modify_worksheet':
            ws = self.workbook[target] if target in self.workbook.sheetnames else None
            if ws:
                if 'tab_color' in details:
                    ws.sheet_properties.tabColor = details['tab_color']
                if 'freeze_pane' in details:
                    ws.freeze_panes = details['freeze_pane']
            else:
                result.add_error(f"Worksheet '{target}' not found")

        elif operation == 'add_formula':
            ws_name = details.get('worksheet', target)
            ws = self.workbook[ws_name] if ws_name in self.workbook.sheetnames else None
            if ws:
                cell_ref = details.get('cell')
                formula = details.get('formula')
                if cell_ref and formula:
                    ws[cell_ref].value = formula
            else:
                result.add_error(f"Worksheet '{ws_name}' not found")

        elif operation == 'add_chart':
            ws = self.workbook[target] if target in self.workbook.sheetnames else None
            if ws:
                self._create_chart_in_sheet(ws, details)
            else:
                result.add_error(f"Worksheet '{target}' not found")

        elif operation == 'add_table':
            ws = self.workbook[target] if target in self.workbook.sheetnames else None
            if ws:
                self._create_table_in_sheet(ws, details)
            else:
                result.add_error(f"Worksheet '{target}' not found")

        elif operation == 'set_tab_color':
            ws = self.workbook[target] if target in self.workbook.sheetnames else None
            if ws:
                ws.sheet_properties.tabColor = details.get('color', '4472C4')
            else:
                result.add_error(f"Worksheet '{target}' not found")

        elif operation == 'freeze_panes':
            ws = self.workbook[target] if target in self.workbook.sheetnames else None
            if ws:
                ws.freeze_panes = details.get('cell', 'A2')
            else:
                result.add_error(f"Worksheet '{target}' not found")

        else:
            result.add_error(f"Unknown operation: {operation}")

        return result

    def _create_chart_in_sheet(self, ws: Worksheet, chart_spec: Dict[str, Any]):
        """Create a chart in an existing worksheet."""
        chart_type = chart_spec.get('type', 'column').lower()
        title = chart_spec.get('title', 'Chart')
        data_range = chart_spec.get('data_range', 'A1:B10')
        position = chart_spec.get('position', 'F2')

        # Similar to ExcelEngine._create_chart but simplified
        if chart_type == 'bar':
            chart = BarChart()
        elif chart_type == 'column':
            chart = BarChart()
            chart.type = "col"
        elif chart_type == 'line':
            chart = LineChart()
        elif chart_type == 'pie':
            chart = PieChart()
        elif chart_type == 'doughnut':
            chart = DoughnutChart()
        else:
            chart = BarChart()

        chart.title = title
        chart.style = 2

        try:
            min_col, min_row, max_col, max_row = range_boundaries(data_range)
            cat_range = chart_spec.get('category_range', f"{get_column_letter(min_col)}{min_row+1}:{get_column_letter(min_col)}{max_row}")
            val_range = chart_spec.get('value_range', f"{get_column_letter(min_col+1)}{min_row+1}:{get_column_letter(max_col)}{max_row}")

            cats = Reference(ws, range_string=cat_range)
            data = Reference(ws, range_string=val_range)

            if chart_type in ('pie', 'doughnut'):
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)
            else:
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)

            ws.add_chart(chart, position)
        except Exception as e:
            logger.warning(f"Failed to create chart in existing sheet: {e}")

    def _create_table_in_sheet(self, ws: Worksheet, table_spec: Dict[str, Any]):
        """Create a table in an existing worksheet."""
        table_name = table_spec.get('name')
        table_range = table_spec.get('range', ws.dimensions)

        if not table_name:
            return

        try:
            table = Table(displayName=table_name, ref=table_range)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showRowStripes=True,
            )
            ws.add_table(table)
        except Exception as e:
            logger.warning(f"Failed to create table in existing sheet: {e}")

    def undo_changes(self) -> ValidationResult:
        """Undo all changes and restore original workbook."""
        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        if self._backup is None:
            result.add_error("No backup available to undo")
            return result

        try:
            from io import BytesIO
            self.workbook = load_workbook(BytesIO(self._backup), keep_vba=False)
        except Exception as e:
            result.is_valid = False
            result.errors.append(f"Failed to restore backup: {str(e)}")

        return result

    def get_workbook_bytes(self) -> bytes:
        """Get the edited workbook as bytes."""
        if not self.workbook:
            return b""

        from io import BytesIO
        buffer = BytesIO()
        self.workbook.save(buffer)
        buffer.seek(0)
        return buffer.read()


def create_excel_engine(config=None) -> ExcelEngine:
    """Factory function to create an Excel engine."""
    return ExcelEngine(config)


def create_workbook_editor(config=None) -> WorkbookEditor:
    """Factory function to create a workbook editor."""
    return WorkbookEditor(config)