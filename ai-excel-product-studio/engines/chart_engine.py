"""
Chart Engine for AI Excel Product Studio.
Handles chart creation, configuration, and recommendations.
"""

from typing import Dict, List, Any, Optional, Tuple
from dataclasses import dataclass
from enum import Enum
from copy import deepcopy

from openpyxl.chart import (
    BarChart, LineChart, PieChart, DoughnutChart, AreaChart,
    ScatterChart, RadarChart, Reference, Series
)
from openpyxl.chart.axis import DateAxis, ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.drawing.anchor import TwoCellAnchor
from openpyxl.utils import range_boundaries, get_column_letter

from config import CHART_PALETTES, get_theme
from utils.validators import ChartType


class ChartStyle(Enum):
    """Predefined chart styles."""
    MODERN = "modern"
    MINIMAL = "minimal"
    COLORFUL = "colorful"
    PROFESSIONAL = "professional"
    DARK = "dark"


@dataclass
class ChartConfig:
    """Configuration for a chart."""
    chart_type: ChartType
    title: str
    data_range: str
    category_range: Optional[str] = None
    value_range: Optional[str] = None
    series: List[Dict[str, Any]] = None
    x_axis_title: Optional[str] = None
    y_axis_title: Optional[str] = None
    position: str = "F2"
    style: ChartStyle = ChartStyle.MODERN
    show_legend: bool = True
    show_data_labels: bool = False
    data_label_format: Optional[str] = None
    width: int = 15  # cm
    height: int = 10  # cm
    theme_colors: List[str] = None


class ChartEngine:
    """Engine for creating and managing charts in Excel."""

    def __init__(self, theme_name: str = "Modern Professional"):
        self.theme_name = theme_name
        self.theme = get_theme(theme_name)
        self.palette = CHART_PALETTES.get(theme_name, CHART_PALETTES["Modern Professional"])

    def create_chart(self, ws, config: ChartConfig) -> bool:
        """Create a chart in the worksheet based on configuration."""
        try:
            chart = self._create_chart_object(config)
            if not chart:
                return False

            self._configure_chart(chart, config, ws)
            self._set_chart_data(chart, config, ws)
            self._apply_style(chart, config)
            self._position_chart(ws, chart, config.position, config.width, config.height)

            return True

        except Exception as e:
            print(f"Chart creation failed: {e}")
            return False

    def _create_chart_object(self, config: ChartConfig):
        """Create the appropriate chart object based on type."""
        chart_type = config.chart_type

        if chart_type == ChartType.BAR:
            chart = BarChart()
            chart.type = "bar"
        elif chart_type == ChartType.COLUMN:
            chart = BarChart()
            chart.type = "col"
        elif chart_type == ChartType.LINE:
            chart = LineChart()
        elif chart_type == ChartType.PIE:
            chart = PieChart()
        elif chart_type == ChartType.DOUGHNUT:
            chart = DoughnutChart()
        elif chart_type == ChartType.AREA:
            chart = AreaChart()
        elif chart_type == ChartType.SCATTER:
            chart = ScatterChart()
        elif chart_type == ChartType.RADAR:
            chart = RadarChart()
        else:
            chart = BarChart()
            chart.type = "col"

        chart.title = config.title
        return chart

    def _configure_chart(self, chart, config: ChartConfig, ws):
        """Configure chart axes, legend, and labels."""
        # Legend
        if not config.show_legend:
            chart.legend = None
        else:
            chart.legend.position = 'r'  # right

        # Data labels
        if config.show_data_labels:
            chart.dataLabels = DataLabelList()
            chart.dataLabels.showVal = True
            if config.data_label_format:
                chart.dataLabels.formatCode = config.data_label_format

        # Axis titles
        if config.x_axis_title:
            chart.x_axis.title = config.x_axis_title
        if config.y_axis_title:
            chart.y_axis.title = config.y_axis_title

        # Style
        chart.style = 2

    def _set_chart_data(self, chart, config: ChartConfig, ws):
        """Set chart data references."""
        try:
            if config.category_range and config.value_range:
                cats = Reference(ws, range_string=config.category_range)
                data = Reference(ws, range_string=config.value_range)
            elif config.data_range:
                # Parse data range
                min_col, min_row, max_col, max_row = range_boundaries(config.data_range)
                # Assume first column is categories, rest are values
                cats = Reference(ws, min_col=min_col, min_row=min_row+1, max_row=max_row)
                data = Reference(ws, min_col=min_col+1, min_row=min_row, max_col=max_col, max_row=max_row)
            else:
                return

            if config.chart_type in (ChartType.PIE, ChartType.DOUGHNUT):
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)
            else:
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)

        except Exception as e:
            print(f"Failed to set chart data: {e}")

    def _apply_style(self, chart, config: ChartConfig):
        """Apply visual styling to the chart."""
        colors = config.theme_colors or self.palette

        # Style series
        for i, series in enumerate(chart.series):
            if i < len(colors):
                color = colors[i].lstrip('#')
                series.graphicalProperties.solidFill = color
                if hasattr(series.graphicalProperties, 'line'):
                    series.graphicalProperties.line.solidFill = color

        # Apply theme-specific styling
        if config.style == ChartStyle.MINIMAL:
            chart.legend.position = 'b'
            for series in chart.series:
                series.graphicalProperties.line.width = 0

        elif config.style == ChartStyle.DARK:
            chart.legend.font = type('Font', (), {'color': 'FFFFFF'})()
            chart.title.font = type('Font', (), {'color': 'FFFFFF'})()

    def _position_chart(self, ws, chart, position: str, width_cm: int, height_cm: int):
        """Position and size the chart."""
        from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.utils.units import cm_to_EMU

        # Convert position to anchor
        try:
            col_letter = ''.join([c for c in position if c.isalpha()])
            row_num = int(''.join([c for c in position if c.isdigit()]))
            col_idx = get_column_letter(col_idx) if isinstance(col_letter, str) else 6

            anchor = OneCellAnchor(
                _from=type('From', (), {
                    'col': col_idx - 1,
                    'colOff': 0,
                    'row': row_num - 1,
                    'rowOff': 0
                })(),
                ext=XDRPositiveSize2D(
                    cx=cm_to_EMU(width_cm),
                    cy=cm_to_EMU(height_cm)
                )
            )
            chart.anchor = anchor
            ws.add_chart(chart, position)
        except Exception:
            # Fallback to simple positioning
            ws.add_chart(chart, position)

    def recommend_charts(self, ws, data_range: str) -> List[Dict[str, Any]]:
        """Recommend appropriate chart types for a data range."""
        try:
            min_col, min_row, max_col, max_row = range_boundaries(data_range)
            num_series = max_col - min_col
            num_points = max_row - min_row

            recommendations = []

            # Single series, few points -> Column/Bar
            if num_series == 1 and num_points <= 20:
                recommendations.append({
                    "type": ChartType.COLUMN.value,
                    "title": "Column Chart",
                    "reason": "Good for comparing values across categories",
                    "confidence": 0.9
                })
                recommendations.append({
                    "type": ChartType.BAR.value,
                    "title": "Bar Chart",
                    "reason": "Better for long category labels",
                    "confidence": 0.8
                })

            # Single series, many points -> Line
            if num_series == 1 and num_points > 10:
                recommendations.append({
                    "type": ChartType.LINE.value,
                    "title": "Line Chart",
                    "reason": "Shows trends over many data points",
                    "confidence": 0.9
                })

            # Multiple series -> Combo or grouped
            if num_series > 1:
                recommendations.append({
                    "type": ChartType.COLUMN.value,
                    "title": "Grouped Column Chart",
                    "reason": "Compare multiple series across categories",
                    "confidence": 0.85
                })
                recommendations.append({
                    "type": ChartType.LINE.value,
                    "title": "Multi-line Chart",
                    "reason": "Compare trends across series",
                    "confidence": 0.8
                })

            # Proportional data -> Pie/Doughnut
            if num_series == 1 and num_points <= 8:
                recommendations.append({
                    "type": ChartType.PIE.value,
                    "title": "Pie Chart",
                    "reason": "Show proportion of total",
                    "confidence": 0.7
                })
                recommendations.append({
                    "type": ChartType.DOUGHNUT.value,
                    "title": "Doughnut Chart",
                    "reason": "Modern alternative to pie",
                    "confidence": 0.75
                })

            # Two numeric series -> Scatter
            if num_series == 2 and num_points > 5:
                recommendations.append({
                    "type": ChartType.SCATTER.value,
                    "title": "Scatter Plot",
                    "reason": "Show relationship between two variables",
                    "confidence": 0.8
                })

            return sorted(recommendations, key=lambda x: x["confidence"], reverse=True)

        except Exception:
            return []

    def create_dashboard_charts(self, ws, kpi_data: List[Dict[str, Any]], start_cell: str = "A1") -> List[str]:
        """Create a set of KPI charts for a dashboard."""
        created = []

        # Group KPIs by type
        single_value = [k for k in kpi_data if k.get('type') in ('sum', 'count', 'average', 'max', 'min')]
        trend_data = [k for k in kpi_data if k.get('type') == 'trend']
        comparison_data = [k for k in kpi_data if k.get('type') == 'comparison']

        # Create KPI cards (not charts, but formatted cells)
        row = 1
        for i, kpi in enumerate(single_value[:4]):  # Max 4 KPI cards
            col = (i % 4) + 1
            cell = ws.cell(row=row, column=col, value=kpi.get('label', 'KPI'))
            cell.font = cell.font.copy(bold=True, size=14)
            cell.alignment = type('Alignment', (), {'horizontal': 'center'})()

            value_cell = ws.cell(row=row+1, column=col, value=kpi.get('formula', '=0'))
            value_cell.font = value_cell.font.copy(bold=True, size=24, color='1e3a5f')
            value_cell.alignment = type('Alignment', (), {'horizontal': 'center'})()

        return created

    def create_comparison_chart(self, ws, config: ChartConfig) -> bool:
        """Create a comparison chart (actual vs target, year over year, etc.)."""
        config.chart_type = ChartType.COLUMN
        config.style = ChartStyle.PROFESSIONAL
        return self.create_chart(ws, config)

    def create_trend_chart(self, ws, config: ChartConfig) -> bool:
        """Create a trend/line chart."""
        config.chart_type = ChartType.LINE
        config.style = ChartStyle.MODERN
        return self.create_chart(ws, config)

    def create_distribution_chart(self, ws, config: ChartConfig) -> bool:
        """Create a distribution chart (histogram-like)."""
        config.chart_type = ChartType.COLUMN
        config.style = ChartStyle.COLORFUL
        config.show_data_labels = True
        return self.create_chart(ws, config)

    def create_composition_chart(self, ws, config: ChartConfig) -> bool:
        """Create a composition chart (pie/doughnut)."""
        config.chart_type = ChartType.DOUGHNUT
        config.style = ChartStyle.MODERN
        config.show_data_labels = True
        config.data_label_format = '0%'
        return self.create_chart(ws, config)

    def update_chart(self, ws, chart_title: str, updates: Dict[str, Any]) -> bool:
        """Update an existing chart."""
        for chart in ws._charts:
            if chart.title == chart_title:
                try:
                    if 'title' in updates:
                        chart.title = updates['title']
                    if 'style' in updates:
                        chart.style = updates['style']
                    if 'show_legend' in updates:
                        if updates['show_legend']:
                            chart.legend.position = 'r'
                        else:
                            chart.legend = None
                    return True
                except Exception:
                    return False
        return False

    def delete_chart(self, ws, chart_title: str) -> bool:
        """Delete a chart from worksheet."""
        for i, chart in enumerate(ws._charts):
            if chart.title == chart_title:
                ws._charts.pop(i)
                return True
        return False


def create_chart_engine(theme_name: str = "Modern Professional") -> ChartEngine:
    """Factory function to create a chart engine."""
    return ChartEngine(theme_name)