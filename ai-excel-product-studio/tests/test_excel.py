"""
Tests for Excel engine functionality.
"""

import pytest
import io
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from engines import (
    create_excel_engine, ExcelEngine,
    create_specification_engine, SpecificationEngine,
    create_validation_engine, ValidationEngine
)
from utils.validators import (
    WorkbookSpec, WorksheetSpec, ColumnSpec, DataType, ChartType
)


class TestExcelEngine:
    """Test Excel workbook generation."""

    def setup_method(self):
        """Set up test fixtures."""
        self.excel_engine = create_excel_engine()
        self.spec_engine = create_specification_engine()
        self.validation_engine = create_validation_engine()

    def create_sample_spec(self) -> WorkbookSpec:
        """Create a sample workbook specification for testing."""
        return WorkbookSpec(
            title="Test Workbook",
            description="A test workbook",
            design_theme="Modern Professional",
            currency="USD",
            target_platform="excel",
            sample_data_rows=5,
            user_instructions="Test instructions",
            worksheets=[
                WorksheetSpec(
                    name="Data",
                    purpose="Test data sheet",
                    columns=[
                        ColumnSpec(name="ID", data_type=DataType.NUMBER, width=10),
                        ColumnSpec(name="Name", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Amount", data_type=DataType.CURRENCY, width=15),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=15,
                                   validation={"type": "list", "options": ["Active", "Inactive"]}),
                        ColumnSpec(name="Total", data_type=DataType.FORMULA, width=15,
                                   formula="=SUM(C2:C100)"),
                    ],
                    freeze_pane="A2",
                    tab_color="4472C4",
                    charts=[{
                        "type": "column",
                        "title": "Amount by ID",
                        "data_range": "A1:C6",
                        "category_range": "A2:A6",
                        "value_range": "C2:C6",
                    }],
                    tables=[{
                        "name": "DataTable",
                        "range": "A1:E6",
                        "columns": [
                            {"name": "ID", "type": "number"},
                            {"name": "Name", "type": "text"},
                            {"name": "Amount", "type": "currency"},
                            {"name": "Status", "type": "text"},
                            {"name": "Total", "type": "formula"},
                        ]
                    }],
                ),
                WorksheetSpec(
                    name="Summary",
                    purpose="Summary sheet",
                    columns=[
                        ColumnSpec(name="Metric", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Value", data_type=DataType.CURRENCY, width=15),
                    ],
                    kpis=[
                        {"name": "total", "label": "Total", "formula": "=SUM(Data!C:C)", "format": "currency"},
                        {"name": "count", "label": "Count", "formula": "=COUNTA(Data!A:A)-1", "format": "number"},
                    ],
                ),
            ]
        )

    def test_generate_workbook(self):
        """Test workbook generation from specification."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)

        assert result.is_valid, f"Generation failed: {result.errors}"
        assert result.data is not None
        assert "workbook" in result.data

        workbook = result.data["workbook"]
        assert workbook is not None
        assert len(workbook.sheetnames) == 2
        assert "Data" in workbook.sheetnames
        assert "Summary" in workbook.sheetnames

    def test_workbook_has_correct_structure(self):
        """Test generated workbook has correct structure."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        # Check Data sheet
        data_ws = workbook["Data"]
        assert data_ws.max_row >= 2  # Header + at least 1 data row
        assert data_ws.max_column == 5
        assert data_ws.cell(row=1, column=1).value == "ID"
        assert data_ws.cell(row=1, column=2).value == "Name"
        assert data_ws.cell(row=1, column=3).value == "Amount"
        assert data_ws.cell(row=1, column=4).value == "Status"
        assert data_ws.cell(row=1, column=5).value == "Total"

        # Check Summary sheet
        summary_ws = workbook["Summary"]
        assert summary_ws.cell(row=1, column=1).value == "Metric"
        assert summary_ws.cell(row=1, column=2).value == "Value"

    def test_formulas_written(self):
        """Test that formulas are written to cells."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        # Check formula in Total column (column 5)
        total_cell = data_ws.cell(row=2, column=5)
        assert total_cell.value is not None
        assert isinstance(total_cell.value, str)
        assert total_cell.value.startswith("=")

    def test_data_validation_added(self):
        """Test data validation is added."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        # Check that data validation exists for Status column
        assert len(data_ws.data_validations.dataValidation) > 0

    def test_tables_created(self):
        """Test Excel tables are created."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        assert "DataTable" in data_ws.tables

    def test_charts_created(self):
        """Test charts are created."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        assert len(data_ws._charts) == 1
        chart = data_ws._charts[0]
        assert chart.title == "Amount by ID"

    def test_freeze_panes(self):
        """Test freeze panes are set."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        assert data_ws.freeze_panes == "A2"

    def test_tab_colors(self):
        """Test tab colors are set."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook = result.data["workbook"]

        data_ws = workbook["Data"]
        assert data_ws.sheet_properties.tabColor == "4472C4"

    def test_get_workbook_bytes(self):
        """Test getting workbook as bytes."""
        spec = self.create_sample_spec()
        result = self.excel_engine.generate_workbook(spec)

        workbook_bytes = self.excel_engine.get_workbook_bytes()
        assert isinstance(workbook_bytes, bytes)
        assert len(workbook_bytes) > 0

        # Verify it's a valid xlsx
        wb = load_workbook(io.BytesIO(workbook_bytes))
        assert len(wb.sheetnames) == 2


class TestSpecificationEngine:
    """Test specification engine functionality."""

    def setup_method(self):
        self.spec_engine = create_specification_engine()

    def test_create_sample_spec(self):
        """Test creating sample specification."""
        result = self.spec_engine.create_sample_spec("basic")
        assert result.is_valid
        assert self.spec_engine.get_spec() is not None

        spec = self.spec_engine.get_spec()
        assert spec.title == "Sample Workbook"
        assert len(spec.worksheets) == 2

    def test_create_financial_template(self):
        """Test financial template creation."""
        result = self.spec_engine.create_sample_spec("financial")
        assert result.is_valid

        spec = self.spec_engine.get_spec()
        assert spec.title == "Financial Tracker"
        assert len(spec.worksheets) == 4

    def test_add_worksheet(self):
        """Test adding worksheet to spec."""
        self.spec_engine.create_sample_spec("basic")
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        new_ws = WorksheetSpec(
            name="NewSheet",
            purpose="Test sheet",
            columns=[ColumnSpec(name="Col1", data_type=DataType.TEXT)]
        )
        result = self.spec_engine.add_worksheet(new_ws)
        assert result.is_valid

        spec = self.spec_engine.get_spec()
        assert len(spec.worksheets) == 3
        assert any(ws.name == "NewSheet" for ws in spec.worksheets)

    def test_remove_worksheet(self):
        """Test removing worksheet from spec."""
        self.spec_engine.create_sample_spec("basic")
        result = self.spec_engine.remove_worksheet("Input")
        assert result.is_valid

        spec = self.spec_engine.get_spec()
        assert len(spec.worksheets) == 1
        assert all(ws.name != "Input" for ws in spec.worksheets)

    def test_validation(self):
        """Test specification validation."""
        self.spec_engine.create_sample_spec("basic")
        result = self.spec_engine.validate_current()
        assert result.is_valid


class TestValidationEngine:
    """Test validation engine."""

    def setup_method(self):
        self.validation_engine = create_validation_engine()
        self.excel_engine = create_excel_engine()
        self.spec_engine = create_specification_engine()

    def test_validate_workbook_bytes(self):
        """Test validating generated workbook bytes."""
        spec = self.spec_engine.create_sample_spec("basic")
        spec = self.spec_engine.get_spec()

        result = self.excel_engine.generate_workbook(spec)
        workbook_bytes = self.excel_engine.get_workbook_bytes()

        val_result = self.validation_engine.validate_workbook_bytes(workbook_bytes)
        # Should have no critical errors
        assert val_result.is_valid or len(val_result.errors) == 0

    def test_validate_generated_vs_spec(self):
        """Test validation against specification."""
        spec = self.spec_engine.get_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook_bytes = self.excel_engine.get_workbook_bytes()

        val_result = self.validation_engine.validate_generated_vs_spec(workbook_bytes, spec)
        # May have warnings but should not have critical errors for basic spec
        assert len([e for e in val_result.errors if "missing" in e.lower()]) == 0


if __name__ == "__main__":
    pytest.main([__file__, "-v"])