"""
Preview Engine for AI Excel Product Studio.
Generates visual previews of workbooks, worksheets, and charts.
"""

import io
import base64
from typing import Dict, List, Any, Optional, Tuple
from pathlib import Path
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart
from openpyxl.drawing.image import Image as XLImage

from PIL import Image, ImageDraw, ImageFont, ImageColor
import pandas as pd

from config import get_theme, get_config
from utils.helpers import rgb_to_hex, hex_to_rgb, get_file_size_str


class PreviewEngine:
    """Engine for generating visual previews of Excel workbooks."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.default_width = 1200
        self.default_height = 800
        self.cell_width = 100
        self.cell_height = 30
        self.header_height = 40
        self.max_preview_rows = 20
        self.max_preview_cols = 15

    def generate_workbook_preview(self, workbook_bytes: bytes) -> Dict[str, Any]:
        """Generate a complete workbook preview with all worksheets."""
        try:
            wb = load_workbook(io.BytesIO(workbook_bytes), data_only=True)
        except Exception as e:
            return {"error": f"Failed to load workbook: {str(e)}"}

        preview = {
            "workbook_info": {
                "sheet_names": wb.sheetnames,
                "sheet_count": len(wb.sheetnames),
                "properties": {
                    "title": wb.properties.title or "",
                    "subject": wb.properties.subject or "",
                    "creator": wb.properties.creator or "",
                    "created": str(wb.properties.created) if wb.properties.created else "",
                    "modified": str(wb.properties.modified) if wb.properties.modified else "",
                }
            },
            "worksheets": {},
            "thumbnails": {}
        }

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            ws_preview = self.generate_worksheet_preview(ws)
            preview["worksheets"][sheet_name] = ws_preview

            # Generate thumbnail image
            thumb = self.render_worksheet_image(ws)
            if thumb:
                preview["thumbnails"][sheet_name] = thumb

        return preview

    def generate_worksheet_preview(self, ws) -> Dict[str, Any]:
        """Generate preview data for a single worksheet."""
        max_row = min(ws.max_row, self.max_preview_rows)
        max_col = min(ws.max_column, self.max_preview_cols)

        headers = []
        rows = []
        styles = []

        # Get headers
        for col in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col)
            headers.append({
                "name": cell.value or f"Column {col}",
                "type": self._infer_type(cell),
                "width": ws.column_dimensions[get_column_letter(col)].width or 15
            })

        # Get data rows
        for row in range(2, max_row + 1):
            row_data = []
            row_styles = []
            for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                row_data.append(self._format_cell_value(cell))
                row_styles.append(self._extract_cell_style(cell))
            rows.append(row_data)
            styles.append(row_styles)

        # Get charts info
        charts = []
        for chart in ws._charts:
            charts.append({
                "title": chart.title or "Chart",
                "type": chart.__class__.__name__,
                "position": str(chart.anchor) if chart.anchor else "unknown"
            })

        # Get tables info
        tables = []
        for table_name, table in ws.tables.items():
            tables.append({
                "name": table_name,
                "range": table.ref,
                "columns": [col.name for col in table.tableColumns]
            })

        return {
            "name": ws.title,
            "dimensions": ws.dimensions,
            "max_row": ws.max_row,
            "max_column": ws.max_column,
            "headers": headers,
            "rows": rows,
            "styles": styles,
            "charts": charts,
            "tables": tables,
            "freeze_panes": ws.freeze_panes,
            "tab_color": ws.sheet_properties.tabColor if ws.sheet_properties else None,
            "protection": ws.protection.sheet if ws.protection else False,
        }

    def render_worksheet_image(self, ws, max_rows: int = 15, max_cols: int = 12) -> Optional[str]:
        """Render a worksheet as a base64 encoded PNG image."""
        try:
            max_row = min(ws.max_row, max_rows)
            max_col = min(ws.max_column, max_cols)

            # Calculate image dimensions
            img_width = max_col * self.cell_width + 50
            img_height = (max_row + 1) * self.cell_height + 50

            # Create image
            img = Image.new('RGB', (img_width, img_height), color='white')
            draw = ImageDraw.Draw(img)

            # Try to load a font
            try:
                font = ImageFont.truetype("arial.ttf", 11)
                header_font = ImageFont.truetype("arialbd.ttf", 12)
            except Exception:
                font = ImageFont.load_default()
                header_font = ImageFont.load_default()

            # Theme colors
            theme = get_theme("Modern Professional")
            header_bg = theme.get("primary", "#1e3a5f")
            header_fg = "#ffffff"
            grid_color = "#e2e8f0"
            alt_row_color = "#f8fafc"

            # Draw headers
            for col in range(1, max_col + 1):
                x = (col - 1) * self.cell_width + 25
                y = 10
                cell = ws.cell(row=1, column=col)

                # Header background
                draw.rectangle(
                    [x, y, x + self.cell_width, y + self.header_height],
                    fill=header_bg,
                    outline=grid_color
                )

                # Header text
                text = str(cell.value) if cell.value else f"Col {col}"
                # Truncate text if too long
                if len(text) > 15:
                    text = text[:12] + "..."
                bbox = draw.textbbox((0, 0), text, font=header_font)
                text_width = bbox[2] - bbox[0]
                text_x = x + (self.cell_width - text_width) // 2
                draw.text((text_x, y + 8), text, fill=header_fg, font=header_font)

            # Draw data rows
            for row in range(2, max_row + 1):
                for col in range(1, max_col + 1):
                    x = (col - 1) * self.cell_width + 25
                    y = (row - 1) * self.cell_height + self.header_height + 10
                    cell = ws.cell(row=row, column=col)

                    # Alternating row background
                    bg_color = alt_row_color if row % 2 == 0 else "white"

                    draw.rectangle(
                        [x, y, x + self.cell_width, y + self.cell_height],
                        fill=bg_color,
                        outline=grid_color
                    )

                    # Cell value
                    text = self._format_cell_value(cell)
                    if len(text) > 18:
                        text = text[:15] + "..."

                    # Determine text color based on cell type
                    text_color = "#1e293b"
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                        text_color = "#059669"  # Formula color
                    elif isinstance(cell.value, (int, float)):
                        text_color = "#1e3a5f"  # Number color

                    draw.text((x + 5, y + 5), text, fill=text_color, font=font)

            # Convert to base64
            buffer = io.BytesIO()
            img.save(buffer, format='PNG')
            buffer.seek(0)
            return base64.b64encode(buffer.read()).decode()

        except Exception as e:
            print(f"Failed to render worksheet image: {e}")
            return None

    def render_chart_image(self, chart, width: int = 600, height: int = 400) -> Optional[str]:
        """Render a chart as an image (placeholder - openpyxl doesn't render charts)."""
        # This is a placeholder - openpyxl doesn't support chart rendering
        # In a real implementation, you'd use a headless browser or matplotlib
        # to render the chart, or use the chart data to recreate with matplotlib
        return None

    def create_dashboard_preview(self, workbook_bytes: bytes) -> Dict[str, Any]:
        """Create a dashboard-style preview showing KPIs and charts."""
        try:
            wb = load_workbook(io.BytesIO(workbook_bytes), data_only=True)
        except Exception as e:
            return {"error": f"Failed to load workbook: {str(e)}"}

        dashboard = {
            "kpis": [],
            "charts": [],
            "tables": [],
            "summary": {}
        }

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            # Extract KPI-like cells (large numbers, formatted cells)
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
                for cell in row:
                    if cell.value and self._looks_like_kpi(cell):
                        dashboard["kpis"].append({
                            "sheet": sheet_name,
                            "cell": cell.coordinate,
                            "label": self._find_kpi_label(ws, cell),
                            "value": cell.value,
                            "format": cell.number_format
                        })

            # Collect charts
            for chart in ws._charts:
                dashboard["charts"].append({
                    "sheet": sheet_name,
                    "title": chart.title or "Chart",
                    "type": chart.__class__.__name__,
                })

            # Collect tables
            for table_name, table in ws.tables.items():
                dashboard["tables"].append({
                    "sheet": sheet_name,
                    "name": table_name,
                    "range": table.ref
                })

        return dashboard

    def _infer_type(self, cell) -> str:
        """Infer the data type of a cell."""
        if cell.value is None:
            return "empty"
        if isinstance(cell.value, bool):
            return "boolean"
        if isinstance(cell.value, (int, float)):
            if cell.number_format and '%' in cell.number_format:
                return "percentage"
            if cell.number_format and any(c in cell.number_format for c in ['$', '€', '£', '¥']):
                return "currency"
            if cell.number_format and any(c in cell.number_format for c in ['Y', 'M', 'D', 'd', 'm', 'y']):
                return "date"
            return "number"
        if isinstance(cell.value, str):
            if cell.value.startswith('='):
                return "formula"
            if cell.number_format and any(c in cell.number_format for c in ['Y', 'M', 'D', 'd', 'm', 'y']):
                return "date"
            return "text"
        if isinstance(cell.value, datetime):
            return "datetime"
        return "unknown"

    def _format_cell_value(self, cell) -> str:
        """Format a cell value for display."""
        if cell.value is None:
            return ""
        if isinstance(cell.value, (int, float)):
            if cell.number_format and '%' in cell.number_format:
                return f"{cell.value * 100:.1f}%"
            if cell.number_format and any(c in cell.number_format for c in ['$', '€', '£', '¥']):
                return f"${cell.value:,.2f}"
            if isinstance(cell.value, float):
                return f"{cell.value:,.2f}"
            return f"{cell.value:,}"
        if isinstance(cell.value, datetime):
            return cell.value.strftime("%Y-%m-%d")
        if isinstance(cell.value, str) and cell.value.startswith('='):
            # Show formula truncated
            formula = cell.value
            if len(formula) > 30:
                return formula[:27] + "..."
            return formula
        return str(cell.value)

    def _extract_cell_style(self, cell) -> Dict[str, Any]:
        """Extract relevant style information from a cell."""
        style = {}
        if cell.font:
            style["bold"] = cell.font.bold or False
            style["color"] = cell.font.color.rgb if cell.font.color and cell.font.color.rgb else "000000"
        if cell.fill and cell.fill.fill_type == 'solid':
            if cell.fill.start_color and cell.fill.start_color.rgb:
                style["bg_color"] = cell.fill.start_color.rgb
        if cell.alignment:
            style["align"] = cell.alignment.horizontal or "general"
        if cell.number_format:
            style["format"] = cell.number_format
        return style

    def _looks_like_kpi(self, cell) -> bool:
        """Heuristic to detect KPI cells."""
        if not cell.value:
            return False

        # Large formatted numbers
        if isinstance(cell.value, (int, float)):
            if abs(cell.value) > 1000:
                return True
            if cell.font and cell.font.bold and cell.font.size and cell.font.size > 14:
                return True

        # Percentage formats
        if cell.number_format and '%' in cell.number_format:
            return True

        # Currency formats with bold
        if cell.number_format and any(c in cell.number_format for c in ['$', '€', '£']):
            if cell.font and cell.font.bold:
                return True

        return False

    def _find_kpi_label(self, ws, cell) -> str:
        """Find a label for a KPI cell (look left or up)."""
        # Look left
        if cell.column > 1:
            left_cell = ws.cell(row=cell.row, column=cell.column - 1)
            if left_cell.value and isinstance(left_cell.value, str):
                return str(left_cell.value)

        # Look up
        if cell.row > 1:
            up_cell = ws.cell(row=cell.row - 1, column=cell.column)
            if up_cell.value and isinstance(up_cell.value, str):
                return str(up_cell.value)

        return f"KPI {cell.coordinate}"

    def generate_spec_preview(self, spec_dict: Dict[str, Any]) -> Dict[str, Any]:
        """Generate a preview from a workbook specification (without creating Excel)."""
        preview = {
            "title": spec_dict.get("title", "Untitled Workbook"),
            "description": spec_dict.get("description", ""),
            "theme": spec_dict.get("design_theme", "Modern Professional"),
            "currency": spec_dict.get("currency", "USD"),
            "worksheets": []
        }

        for ws_spec in spec_dict.get("worksheets", []):
            ws_preview = {
                "name": ws_spec.get("name", "Sheet"),
                "purpose": ws_spec.get("purpose", ""),
                "columns": [],
                "charts": ws_spec.get("charts", []),
                "tables": ws_spec.get("tables", []),
                "kpis": ws_spec.get("kpis", []),
            }

            for col in ws_spec.get("columns", []):
                ws_preview["columns"].append({
                    "name": col.get("name", ""),
                    "type": col.get("data_type", "text"),
                    "formula": col.get("formula"),
                    "validation": col.get("validation"),
                    "description": col.get("description", ""),
                })

            preview["worksheets"].append(ws_preview)

        return preview

    def compare_workbooks(self, wb1_bytes: bytes, wb2_bytes: bytes) -> Dict[str, Any]:
        """Compare two workbooks and return differences."""
        try:
            wb1 = load_workbook(io.BytesIO(wb1_bytes), data_only=True)
            wb2 = load_workbook(io.BytesIO(wb2_bytes), data_only=True)
        except Exception as e:
            return {"error": f"Failed to load workbooks: {str(e)}"}

        comparison = {
            "sheets_only_in_1": [],
            "sheets_only_in_2": [],
            "common_sheets": [],
            "differences": {}
        }

        sheets1 = set(wb1.sheetnames)
        sheets2 = set(wb2.sheetnames)

        comparison["sheets_only_in_1"] = list(sheets1 - sheets2)
        comparison["sheets_only_in_2"] = list(sheets2 - sheets1)
        comparison["common_sheets"] = list(sheets1 & sheets2)

        for sheet_name in comparison["common_sheets"]:
            ws1 = wb1[sheet_name]
            ws2 = wb2[sheet_name]

            diff = self._compare_worksheets(ws1, ws2)
            if diff["has_differences"]:
                comparison["differences"][sheet_name] = diff

        return comparison

    def _compare_worksheets(self, ws1, ws2) -> Dict[str, Any]:
        """Compare two worksheets."""
        diff = {
            "has_differences": False,
            "row_count_diff": ws1.max_row - ws2.max_row,
            "col_count_diff": ws1.max_column - ws2.max_column,
            "cell_differences": [],
            "structure_differences": []
        }

        max_row = max(ws1.max_row, ws2.max_row)
        max_col = max(ws1.max_column, ws2.max_column)

        for row in range(1, min(max_row, 50) + 1):  # Limit comparison
            for col in range(1, min(max_col, 20) + 1):
                cell1 = ws1.cell(row=row, column=col)
                cell2 = ws2.cell(row=row, column=col)

                val1 = cell1.value
                val2 = cell2.value

                if val1 != val2:
                    diff["has_differences"] = True
                    diff["cell_differences"].append({
                        "cell": cell1.coordinate,
                        "old": val1,
                        "new": val2
                    })

        # Compare charts
        charts1 = {c.title: c for c in ws1._charts}
        charts2 = {c.title: c for c in ws2._charts}

        if set(charts1.keys()) != set(charts2.keys()):
            diff["has_differences"] = True
            diff["structure_differences"].append("Charts differ")

        # Compare tables
        tables1 = set(ws1.tables.keys())
        tables2 = set(ws2.tables.keys())

        if tables1 != tables2:
            diff["has_differences"] = True
            diff["structure_differences"].append("Tables differ")

        return diff


def create_preview_engine(config=None) -> PreviewEngine:
    """Factory function to create a preview engine."""
    return PreviewEngine(config)