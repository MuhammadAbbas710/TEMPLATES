"""
PDF Engine for AI Excel Product Studio.
Generates professional PDF user guides and documentation.
"""

import io
import os
from typing import Dict, List, Any, Optional
from pathlib import Path
from datetime import datetime
from dataclasses import dataclass

from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch, cm
from reportlab.lib.colors import HexColor, black, white, grey
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, Image, KeepTogether, HRFlowable
)
from reportlab.platypus.flowables import Flowable
from reportlab.lib.utils import ImageReader

from config import get_theme, get_config
from utils.helpers import image_to_base64, base64_to_image


@dataclass
class PDFConfig:
    """Configuration for PDF generation."""
    page_size: tuple = A4
    margin: float = 1 * inch
    theme_name: str = "Modern Professional"
    brand_name: str = "AI Excel Product Studio"
    include_toc: bool = True
    include_screenshots: bool = True
    watermark: bool = False


class PDFEngine:
    """Engine for generating PDF user guides and documentation."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.pdf_config = PDFConfig()
        self.styles = self._create_styles()

    def _create_styles(self) -> Dict[str, ParagraphStyle]:
        """Create custom paragraph styles."""
        base_styles = getSampleStyleSheet()
        theme = get_theme(self.pdf_config.theme_name)

        primary_color = HexColor(theme.get("primary", "#1e3a5f"))
        secondary_color = HexColor(theme.get("secondary", "#2c5f8a"))
        accent_color = HexColor(theme.get("accent", "#00a86b"))
        text_color = HexColor(theme.get("text", "#1e293b"))
        text_secondary = HexColor(theme.get("text_secondary", "#64748b"))

        styles = {
            'CustomTitle': ParagraphStyle(
                'CustomTitle',
                parent=base_styles['Title'],
                fontSize=28,
                leading=34,
                textColor=primary_color,
                spaceAfter=12,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold',
            ),
            'CustomSubtitle': ParagraphStyle(
                'CustomSubtitle',
                parent=base_styles['Normal'],
                fontSize=16,
                leading=20,
                textColor=text_secondary,
                spaceAfter=24,
                alignment=TA_CENTER,
                fontName='Helvetica',
            ),
            'SectionHeading': ParagraphStyle(
                'SectionHeading',
                parent=base_styles['Heading1'],
                fontSize=18,
                leading=22,
                textColor=primary_color,
                spaceBefore=18,
                spaceAfter=10,
                fontName='Helvetica-Bold',
                borderWidth=0,
                borderPadding=0,
            ),
            'SubSectionHeading': ParagraphStyle(
                'SubSectionHeading',
                parent=base_styles['Heading2'],
                fontSize=14,
                leading=18,
                textColor=secondary_color,
                spaceBefore=12,
                spaceAfter=6,
                fontName='Helvetica-Bold',
            ),
            'BodyText2': ParagraphStyle(
                'BodyText2',
                parent=base_styles['Normal'],
                fontSize=11,
                leading=15,
                textColor=text_color,
                spaceAfter=6,
                alignment=TA_JUSTIFY,
                fontName='Helvetica',
            ),
            'BulletText': ParagraphStyle(
                'BulletText',
                parent=base_styles['Normal'],
                fontSize=11,
                leading=15,
                textColor=text_color,
                spaceAfter=4,
                leftIndent=24,
                bulletIndent=12,
                fontName='Helvetica',
            ),
            'CodeText': ParagraphStyle(
                'CodeText',
                parent=base_styles['Code'],
                fontSize=10,
                leading=13,
                textColor=accent_color,
                backColor=HexColor('#f8fafc'),
                leftIndent=24,
                rightIndent=24,
                spaceBefore=6,
                spaceAfter=6,
                fontName='Courier',
            ),
            'TableHeader': ParagraphStyle(
                'TableHeader',
                parent=base_styles['Normal'],
                fontSize=10,
                leading=13,
                textColor=white,
                fontName='Helvetica-Bold',
                alignment=TA_CENTER,
            ),
            'TableCell': ParagraphStyle(
                'TableCell',
                parent=base_styles['Normal'],
                fontSize=10,
                leading=13,
                textColor=text_color,
                fontName='Helvetica',
                alignment=TA_LEFT,
            ),
            'FooterText': ParagraphStyle(
                'FooterText',
                parent=base_styles['Normal'],
                fontSize=8,
                leading=10,
                textColor=text_secondary,
                fontName='Helvetica',
                alignment=TA_CENTER,
            ),
        }

        return styles

    def generate_user_guide(
        self,
        workbook_spec: Dict[str, Any],
        pdf_config: PDFConfig = None,
        screenshots: Dict[str, str] = None
    ) -> bytes:
        """Generate a complete PDF user guide."""
        if pdf_config:
            self.pdf_config = pdf_config

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(
            buffer,
            pagesize=self.pdf_config.page_size,
            leftMargin=self.pdf_config.margin,
            rightMargin=self.pdf_config.margin,
            topMargin=self.pdf_config.margin,
            bottomMargin=self.pdf_config.margin,
        )

        story = []

        # Build document
        self._add_cover_page(story, workbook_spec)
        story.append(PageBreak())

        if self.pdf_config.include_toc:
            self._add_table_of_contents(story)
            story.append(PageBreak())

        self._add_getting_started(story, workbook_spec)
        story.append(PageBreak())

        self._add_worksheet_guide(story, workbook_spec, screenshots)
        story.append(PageBreak())

        self._add_data_entry_instructions(story, workbook_spec)
        story.append(PageBreak())

        self._add_formula_reference(story, workbook_spec)
        story.append(PageBreak())

        self._add_dashboard_guide(story, workbook_spec, screenshots)
        story.append(PageBreak())

        self._add_customization_guide(story, workbook_spec)
        story.append(PageBreak())

        self._add_troubleshooting(story, workbook_spec)
        story.append(PageBreak())

        self._add_compatibility_info(story, workbook_spec)

        # Build PDF
        doc.build(story, onFirstPage=self._add_page_number, onLaterPages=self._add_page_number)

        buffer.seek(0)
        return buffer.read()

    def _add_cover_page(self, story: List, spec: Dict[str, Any]):
        """Add cover page to the document."""
        story.append(Spacer(1, 2 * inch))

        # Title
        title = spec.get('title', 'User Guide')
        story.append(Paragraph(title, self.styles['CustomTitle']))

        story.append(Spacer(1, 24))

        # Subtitle/Description
        desc = spec.get('description', 'Professional Excel Workbook')
        story.append(Paragraph(desc, self.styles['CustomSubtitle']))

        story.append(Spacer(1, 48))

        # Brand
        story.append(Paragraph(self.pdf_config.brand_name, self.styles['BodyText2']))

        story.append(Spacer(1, 24))

        # Version/Date
        version_text = f"Version 1.0 • {datetime.now().strftime('%B %Y')}"
        story.append(Paragraph(version_text, self.styles['BodyText2']))

        story.append(Spacer(1, 48))

        # Features summary
        worksheets = spec.get('worksheets', [])
        feature_text = f"This workbook contains {len(worksheets)} worksheets with automated calculations, dynamic charts, and professional formatting."
        story.append(Paragraph(feature_text, self.styles['BodyText2']))

    def _add_table_of_contents(self, story: List):
        """Add table of contents."""
        story.append(Paragraph("Table of Contents", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        toc_items = [
            ("1.", "Getting Started", "3"),
            ("2.", "Worksheet Guide", "4"),
            ("3.", "Data Entry Instructions", "6"),
            ("4.", "Formula Reference", "8"),
            ("5.", "Dashboard Guide", "10"),
            ("6.", "Customization Guide", "12"),
            ("7.", "Troubleshooting", "14"),
            ("8.", "Compatibility Information", "15"),
        ]

        for num, title, page in toc_items:
            toc_line = f"{num}  {title}"
            story.append(Paragraph(toc_line, self.styles['BodyText2']))

    def _add_getting_started(self, story: List, spec: Dict[str, Any]):
        """Add getting started section."""
        story.append(Paragraph("1. Getting Started", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        story.append(Paragraph("System Requirements", self.styles['SubSectionHeading']))
        requirements = [
            "Microsoft Excel 2016 or later (Windows/Mac)",
            "Google Sheets (free with Google account)",
            "LibreOffice Calc 7.0 or later",
            "Apple Numbers 10.0 or later (limited formula support)",
        ]
        for req in requirements:
            story.append(Paragraph(f"• {req}", self.styles['BulletText']))

        story.append(Spacer(1, 12))

        story.append(Paragraph("Opening the Workbook", self.styles['SubSectionHeading']))
        steps = [
            "Download the .xlsx file to your computer",
            "Double-click to open in your default spreadsheet application",
            "If prompted, click <b>Enable Content</b> or <b>Enable Editing</b> to activate formulas and macros",
            "The workbook will open to the first worksheet (typically a Dashboard or Instructions sheet)",
        ]
        for i, step in enumerate(steps, 1):
            story.append(Paragraph(f"{i}. {step}", self.styles['BulletText']))

        story.append(Spacer(1, 12))

        story.append(Paragraph("Understanding Sheet Protection", self.styles['SubSectionHeading']))
        story.append(Paragraph(
            "Some worksheets may be protected to prevent accidental changes to formulas. "
            "Input cells (where you enter data) are unlocked. "
            "To unprotect a sheet: go to the <b>Review</b> tab → <b>Unprotect Sheet</b>. "
            "No password is required unless specified.",
            self.styles['BodyText2']
        ))

    def _add_worksheet_guide(self, story: List, spec: Dict[str, Any], screenshots: Dict[str, str] = None):
        """Add worksheet guide section."""
        story.append(Paragraph("2. Worksheet Guide", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        story.append(Paragraph(
            f"This workbook contains {len(spec.get('worksheets', []))} worksheets, each designed for a specific purpose.",
            self.styles['BodyText2']
        ))

        story.append(Spacer(1, 12))

        for i, ws in enumerate(spec.get('worksheets', []), 1):
            ws_name = ws.get('name', f'Sheet {i}')
            ws_purpose = ws.get('purpose', 'General purpose worksheet')
            columns = ws.get('columns', [])
            charts = ws.get('charts', [])
            tables = ws.get('tables', [])
            kpis = ws.get('kpis', [])

            story.append(Paragraph(f"2.{i} {ws_name}", self.styles['SubSectionHeading']))
            story.append(Paragraph(f"<b>Purpose:</b> {ws_purpose}", self.styles['BodyText2']))
            story.append(Spacer(1, 6))

            # Columns table
            if columns:
                story.append(Paragraph("<b>Columns:</b>", self.styles['BodyText2']))
                col_data = [["Column", "Type", "Description", "Validation"]]
                for col in columns:
                    col_name = col.get('name', '')
                    col_type = col.get('data_type', 'text').title()
                    col_desc = col.get('description', '')
                    col_val = ""
                    if col.get('validation'):
                        val = col['validation']
                        if val.get('type') == 'list':
                            col_val = f"Dropdown: {', '.join(val.get('options', [])[:3])}"
                        elif val.get('type') in ('whole', 'decimal'):
                            col_val = f"Number: {val.get('min', '')} to {val.get('max', '')}"
                    col_data.append([col_name, col_type, col_desc, col_val])

                col_table = Table(col_data, colWidths=[1.2*inch, 0.8*inch, 2.5*inch, 1.5*inch])
                col_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), HexColor(get_theme(self.pdf_config.theme_name).get("primary", "#1e3a5f"))),
                    ('TEXTCOLOR', (0, 0), (-1, 0), white),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, -1), 9),
                    ('GRID', (0, 0), (-1, -1), 0.5, grey),
                    ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor('#f8fafc')]),
                ]))
                story.append(col_table)
                story.append(Spacer(1, 12))

            # Charts
            if charts:
                story.append(Paragraph("<b>Charts:</b>", self.styles['BodyText2']))
                for chart in charts:
                    chart_info = f"• {chart.get('title', 'Chart')} ({chart.get('type', 'column').title()})"
                    story.append(Paragraph(chart_info, self.styles['BulletText']))
                story.append(Spacer(1, 6))

            # KPIs
            if kpis:
                story.append(Paragraph("<b>Key Performance Indicators:</b>", self.styles['BodyText2']))
                for kpi in kpis:
                    kpi_info = f"• {kpi.get('label', 'KPI')}: {kpi.get('formula', 'N/A')}"
                    story.append(Paragraph(kpi_info, self.styles['BulletText']))
                story.append(Spacer(1, 6))

            # Screenshot placeholder
            if self.pdf_config.include_screenshots and screenshots:
                if ws_name in screenshots:
                    try:
                        img_data = base64_to_image(screenshots[ws_name])
                        img_buffer = io.BytesIO()
                        img_data.save(img_buffer, format='PNG')
                        img_buffer.seek(0)
                        img = Image(ImageReader(img_buffer), width=6*inch, height=3.5*inch)
                        story.append(img)
                        story.append(Spacer(1, 6))
                    except Exception:
                        pass

            story.append(Spacer(1, 12))

    def _add_data_entry_instructions(self, story: List, spec: Dict[str, Any]):
        """Add data entry instructions section."""
        story.append(Paragraph("3. Data Entry Instructions", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        # Find input sheets
        input_sheets = [
            ws for ws in spec.get('worksheets', [])
            if any(kw in ws.get('name', '').lower() for kw in ['input', 'data', 'entry', 'transaction', 'log'])
        ]

        if not input_sheets:
            input_sheets = spec.get('worksheets', [])[:1]

        for ws in input_sheets:
            ws_name = ws.get('name', 'Worksheet')
            columns = ws.get('columns', [])

            story.append(Paragraph(f"3.1 Entering Data in {ws_name}", self.styles['SubSectionHeading']))

            story.append(Paragraph(
                f"Enter your data starting from row 2 (row 1 contains headers). "
                f"Each column has a specific data type and validation rules:",
                self.styles['BodyText2']
            ))

            # Detailed column instructions
            for col in columns:
                col_name = col.get('name', '')
                col_type = col.get('data_type', 'text')
                col_desc = col.get('description', '')
                validation = col.get('validation')

                story.append(Paragraph(f"<b>{col_name}</b> ({col_type.title()})", self.styles['BodyText2']))
                if col_desc:
                    story.append(Paragraph(col_desc, self.styles['BulletText']))

                if validation:
                    val_type = validation.get('type', '')
                    if val_type == 'list':
                        opts = validation.get('options', [])
                        story.append(Paragraph(
                            f"Select from dropdown: {', '.join(opts)}",
                            self.styles['BulletText']
                        ))
                    elif val_type in ('whole', 'decimal'):
                        min_val = validation.get('min', '')
                        max_val = validation.get('max', '')
                        story.append(Paragraph(
                            f"Enter a number between {min_val} and {max_val}",
                            self.styles['BulletText']
                        ))
                    elif val_type == 'date':
                        story.append(Paragraph(
                            "Enter a date (format: YYYY-MM-DD or use date picker)",
                            self.styles['BulletText']
                        ))

                if col.get('formula'):
                    story.append(Paragraph(
                        f"<i>Note: This column is calculated automatically: {col['formula']}</i>",
                        self.styles['BulletText']
                    ))

                story.append(Spacer(1, 4))

            story.append(Spacer(1, 12))

        # General tips
        story.append(Paragraph("3.2 Data Entry Best Practices", self.styles['SubSectionHeading']))
        tips = [
            "Use dropdown lists where provided for consistency",
            "Don't delete or insert rows in the middle of data tables",
            "Enter data consistently (e.g., same date format throughout)",
            "Don't type over formula columns - they calculate automatically",
            "Save your work frequently (Ctrl+S / Cmd+S)",
        ]
        for tip in tips:
            story.append(Paragraph(f"• {tip}", self.styles['BulletText']))

    def _add_formula_reference(self, story: List, spec: Dict[str, Any]):
        """Add formula reference section."""
        story.append(Paragraph("4. Formula Reference", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        story.append(Paragraph(
            "This section documents the key formulas used in the workbook. "
            "Most formulas reference entire columns (e.g., A:A) so they automatically include new data.",
            self.styles['BodyText2']
        ))

        story.append(Spacer(1, 12))

        # Collect all formulas
        all_formulas = []
        for ws in spec.get('worksheets', []):
            for col in ws.get('columns', []):
                if col.get('formula'):
                    all_formulas.append({
                        'sheet': ws.get('name', ''),
                        'column': col.get('name', ''),
                        'formula': col['formula'],
                        'description': col.get('description', ''),
                    })

            for kpi in ws.get('kpis', []):
                if kpi.get('formula'):
                    all_formulas.append({
                        'sheet': ws.get('name', ''),
                        'column': f"KPI: {kpi.get('label', '')}",
                        'formula': kpi['formula'],
                        'description': f"KPI calculation: {kpi.get('label', '')}",
                    })

        if all_formulas:
            formula_data = [["Sheet", "Column / KPI", "Formula", "Description"]]
            for f in all_formulas:
                formula_data.append([
                    f['sheet'],
                    f['column'],
                    f['formula'],
                    f['description']
                ])

            formula_table = Table(formula_data, colWidths=[1*inch, 1.5*inch, 2*inch, 1.5*inch])
            formula_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), HexColor(get_theme(self.pdf_config.theme_name).get("primary", "#1e3a5f"))),
                ('TEXTCOLOR', (0, 0), (-1, 0), white),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('GRID', (0, 0), (-1, -1), 0.5, grey),
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor('#f8fafc')]),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('FONTNAME', (0, 1), (-1, -1), 'Courier'),  # Formulas in monospace
            ]))
            story.append(formula_table)
        else:
            story.append(Paragraph("No custom formulas defined in this workbook.", self.styles['BodyText2']))

        story.append(Spacer(1, 12))

        # Common formula explanations
        story.append(Paragraph("4.1 Common Formula Patterns Used", self.styles['SubSectionHeading']))

        patterns = [
            ("SUMIF / SUMIFS", "Sum values based on one or multiple criteria (e.g., sum sales by category)"),
            ("COUNTIF / COUNTIFS", "Count cells meeting criteria (e.g., count completed tasks)"),
            ("VLOOKUP / XLOOKUP", "Look up values in a reference table"),
            ("IF / IFERROR", "Conditional logic and error handling"),
            ("Date Functions", "TODAY(), EOMONTH(), WORKDAY() for date calculations"),
            ("Text Functions", "CONCAT, TEXT, LEFT/RIGHT for text manipulation"),
        ]

        for name, desc in patterns:
            story.append(Paragraph(f"<b>{name}:</b> {desc}", self.styles['BulletText']))

    def _add_dashboard_guide(self, story: List, spec: Dict[str, Any], screenshots: Dict[str, str] = None):
        """Add dashboard guide section."""
        story.append(Paragraph("5. Dashboard Guide", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        dashboard_sheets = [
            ws for ws in spec.get('worksheets', [])
            if any(kw in ws.get('name', '').lower() for kw in ['dash', 'summary', 'report', 'overview'])
        ]

        if not dashboard_sheets:
            story.append(Paragraph(
                "This workbook does not contain a dedicated dashboard sheet. "
                "Charts and KPIs are embedded within individual worksheets.",
                self.styles['BodyText2']
            ))
            return

        for ws in dashboard_sheets:
            ws_name = ws.get('name', 'Dashboard')
            story.append(Paragraph(f"5.1 {ws_name} Overview", self.styles['SubSectionHeading']))

            charts = ws.get('charts', [])
            kpis = ws.get('kpis', [])

            if kpis:
                story.append(Paragraph("<b>Key Metrics (KPIs):</b>", self.styles['BodyText2']))
                for kpi in kpis:
                    story.append(Paragraph(
                        f"• <b>{kpi.get('label', 'Metric')}</b> — {kpi.get('description', 'Calculated metric')}",
                        self.styles['BulletText']
                    ))
                story.append(Spacer(1, 6))

            if charts:
                story.append(Paragraph("<b>Charts:</b>", self.styles['BodyText2']))
                for chart in charts:
                    story.append(Paragraph(
                        f"• <b>{chart.get('title', 'Chart')}</b> ({chart.get('type', 'column').title()}) — "
                        f"Shows {chart.get('description', 'data visualization')}",
                        self.styles['BulletText']
                    ))
                story.append(Spacer(1, 6))

            story.append(Paragraph(
                "<b>Using the Dashboard:</b> All charts and KPIs update automatically when you enter data "
                "in the input sheets. No manual refresh is needed in Excel. "
                "In Google Sheets, allow a moment for recalculation.",
                self.styles['BodyText2']
            ))

            if self.pdf_config.include_screenshots and screenshots:
                if ws_name in screenshots:
                    try:
                        img_data = base64_to_image(screenshots[ws_name])
                        img_buffer = io.BytesIO()
                        img_data.save(img_buffer, format='PNG')
                        img_buffer.seek(0)
                        img = Image(ImageReader(img_buffer), width=6*inch, height=3.5*inch)
                        story.append(Spacer(1, 12))
                        story.append(img)
                    except Exception:
                        pass

            story.append(Spacer(1, 12))

    def _add_customization_guide(self, story: List, spec: Dict[str, Any]):
        """Add customization guide section."""
        story.append(Paragraph("6. Customization Guide", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        topics = [
            ("6.1 Changing Colors & Theme",
             "The workbook uses a consistent color theme. To change colors: select cells → Home tab → Fill Color / Font Color. "
             "For theme colors, use Page Layout → Colors → Customize Colors."),
            ("6.2 Adding New Data Rows",
             "Simply start typing in the first empty row below your data. "
             "Tables (if present) will auto-expand. Formulas referencing full columns (A:A) will include new data automatically."),
            ("6.3 Modifying Dropdown Options",
             "To edit dropdown lists: select a cell with dropdown → Data tab → Data Validation → "
             "Edit the Source list. Changes apply to all cells using that validation."),
            ("6.4 Adding New Columns",
             "Insert a new column where needed. If adding a formula column, enter the formula in row 2 and copy down. "
             "Update any charts or pivot tables to include the new column."),
            ("6.5 Adjusting Chart Data Ranges",
             "Right-click a chart → Select Data → Edit the Chart Data Range to include new rows/columns. "
             "Or use full column references in the chart data range."),
            ("6.6 Protecting/Unprotecting Sheets",
             "Review tab → Protect Sheet / Unprotect Sheet. "
             "Input cells are unlocked by default; formula cells are locked. "
             "No password is set unless you add one."),
        ]

        for title, content in topics:
            story.append(Paragraph(title, self.styles['SubSectionHeading']))
            story.append(Paragraph(content, self.styles['BodyText2']))
            story.append(Spacer(1, 8))

    def _add_troubleshooting(self, story: List, spec: Dict[str, Any]):
        """Add troubleshooting section."""
        story.append(Paragraph("7. Troubleshooting", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        issues = [
            ("Formulas show #REF! or #NAME?",
             "This usually means a referenced cell was deleted or a function name isn't recognized. "
             "Check that you haven't deleted rows/columns that formulas depend on. "
             "In Google Sheets, some Excel functions (like XLOOKUP) may not be available."),
            ("Dropdown lists not working",
             "Ensure the sheet isn't protected, or that the validation wasn't removed. "
             "Reapply Data Validation if needed."),
            ("Charts not updating",
             "In Excel, charts update automatically. In Google Sheets, wait a few seconds or refresh the page. "
             "Check that the chart data range includes your new data."),
            ("Numbers stored as text",
             "If numbers won't calculate, they may be formatted as text. "
             "Select the column → Data tab → Text to Columns → Finish."),
            ("Conditional formatting not showing",
             "Check that the conditional formatting rules still exist (Home → Conditional Formatting → Manage Rules). "
             "Ensure the rule ranges cover your data."),
            ("File opens in read-only mode",
             "Save a copy to your local drive (File → Save As) to edit."),
            ("Performance is slow",
             "Large datasets with many formulas can slow down calculation. "
             "Consider: reducing full-column references (A:A) to specific ranges (A2:A1000), "
             "turning off automatic calculation (Formulas → Calculation Options → Manual), "
             "or splitting data across multiple workbooks."),
        ]

        for issue, solution in issues:
            story.append(Paragraph(f"<b>{issue}</b>", self.styles['BodyText2']))
            story.append(Paragraph(solution, self.styles['BulletText']))
            story.append(Spacer(1, 8))

    def _add_compatibility_info(self, story: List, spec: Dict[str, Any]):
        """Add compatibility information section."""
        story.append(Paragraph("8. Compatibility Information", self.styles['SectionHeading']))
        story.append(Spacer(1, 12))

        platforms = [
            ("Microsoft Excel (Windows)", "2016, 2019, 2021, 365", "Full support for all features"),
            ("Microsoft Excel (Mac)", "2016, 2019, 2021, 365", "Full support; some UI differences"),
            ("Google Sheets", "Web, iOS, Android", "Most formulas work; XLOOKUP, some chart types limited"),
            ("LibreOffice Calc", "7.0+", "Good formula support; chart rendering may differ"),
            ("Apple Numbers", "10.0+", "Basic formulas only; limited chart/validation support"),
            ("Excel Online", "Web", "Good support; some advanced features limited"),
        ]

        # Platform table
        plat_data = [["Platform", "Versions", "Compatibility"]]
        for name, versions, compat in platforms:
            plat_data.append([name, versions, compat])

        plat_table = Table(plat_data, colWidths=[2*inch, 1.5*inch, 2.5*inch])
        plat_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), HexColor(get_theme(self.pdf_config.theme_name).get("primary", "#1e3a5f"))),
            ('TEXTCOLOR', (0, 0), (-1, 0), white),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('GRID', (0, 0), (-1, -1), 0.5, grey),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor('#f8fafc')]),
        ]))
        story.append(plat_table)

        story.append(Spacer(1, 24))

        # Feature support notes
        story.append(Paragraph("Feature Support Notes:", self.styles['SubSectionHeading']))
        notes = [
            "• <b>XLOOKUP:</b> Available in Excel 2021/365 and Google Sheets. Use VLOOKUP for older versions.",
            "• <b>Dynamic Arrays (FILTER, SORT, UNIQUE):</b> Excel 2021/365 only. Not in Google Sheets or older Excel.",
            "• <b>Data Validation Dropdowns:</b> Work in all platforms.",
            "• <b>Conditional Formatting:</b> Basic rules work everywhere; color scales/data bars may vary.",
            "• <b>Sheet Protection:</b> Works in Excel and Google Sheets; limited in LibreOffice/Online.",
            "• <b>Charts:</b> Basic types (column, line, pie) work everywhere. Advanced types may render differently.",
        ]
        for note in notes:
            story.append(Paragraph(note, self.styles['BulletText']))

    def _add_page_number(self, canvas, doc):
        """Add page numbers and footer to each page."""
        canvas.saveState()
        page_num = canvas.getPageNumber()
        text = f"{self.pdf_config.brand_name}  •  Page {page_num}"
        canvas.setFont('Helvetica', 8)
        canvas.setFillColor(HexColor('#64748b'))
        canvas.drawCentredString(
            self.pdf_config.page_size[0] / 2,
            0.5 * inch,
            text
        )
        # Header line
        canvas.setStrokeColor(HexColor('#e2e8f0'))
        canvas.setLineWidth(0.5)
        canvas.line(
            self.pdf_config.margin,
            self.pdf_config.page_size[1] - 0.7 * inch,
            self.pdf_config.page_size[0] - self.pdf_config.margin,
            self.pdf_config.page_size[1] - 0.7 * inch
        )
        canvas.restoreState()

    def generate_setup_instructions(self, workbook_spec: Dict[str, Any]) -> bytes:
        """Generate a quick setup instructions PDF."""
        self.pdf_config.include_toc = False
        self.pdf_config.include_screenshots = False

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(
            buffer,
            pagesize=self.pdf_config.page_size,
            leftMargin=self.pdf_config.margin,
            rightMargin=self.pdf_config.margin,
            topMargin=self.pdf_config.margin,
            bottomMargin=self.pdf_config.margin,
        )

        story = []

        story.append(Paragraph("Quick Setup Guide", self.styles['CustomTitle']))
        story.append(Spacer(1, 24))

        story.append(Paragraph(workbook_spec.get('title', 'Workbook'), self.styles['CustomSubtitle']))
        story.append(Spacer(1, 24))

        steps = [
            ("1. Download", "Save the .xlsx file to your computer"),
            ("2. Open", "Double-click to open in Excel, Google Sheets, or LibreOffice"),
            ("3. Enable Content", "Click 'Enable Editing' or 'Enable Content' if prompted"),
            ("4. Start Using", "Go to the first sheet and begin entering your data"),
        ]

        for title, desc in steps:
            story.append(Paragraph(f"<b>{title}</b>", self.styles['SubSectionHeading']))
            story.append(Paragraph(desc, self.styles['BodyText2']))
            story.append(Spacer(1, 12))

        story.append(HRFlowable(width="100%", thickness=1, color=HexColor('#e2e8f0')))
        story.append(Spacer(1, 12))

        story.append(Paragraph("Need Help?", self.styles['SubSectionHeading']))
        story.append(Paragraph(
            "Refer to the full User Guide (User_Guide.pdf) for detailed instructions, "
            "formula references, and troubleshooting.",
            self.styles['BodyText2']
        ))

        doc.build(story, onFirstPage=self._add_page_number, onLaterPages=self._add_page_number)

        buffer.seek(0)
        return buffer.read()


def create_pdf_engine(config=None) -> PDFEngine:
    """Factory function to create a PDF engine."""
    return PDFEngine(config)