"""
Tests for validation engine functionality.
"""

import pytest
from openpyxl import Workbook

from engines import (
    create_validation_engine, ValidationEngine,
    create_excel_engine, ExcelEngine,
    create_specification_engine, SpecificationEngine
)
from utils.validators import (
    WorkbookSpec, WorksheetSpec, ColumnSpec, DataType, validate_json_spec
)


class TestValidationEngine:
    """Test validation engine functionality."""

    def setup_method(self):
        self.validation_engine = create_validation_engine()
        self.excel_engine = create_excel_engine()
        self.spec_engine = create_specification_engine()

    def test_validate_empty_workbook(self):
        """Test validation of empty workbook."""
        wb = Workbook()
        ws = wb.active
        ws.title = "Test"

        # Save to bytes
        import io
        buffer = io.BytesIO()
        wb.save(buffer)
        workbook_bytes = buffer.getvalue()

        result = self.validation_engine.validate_workbook_bytes(workbook_bytes)
        # Empty workbook should have warnings but be valid
        assert result.is_valid or len(result.errors) == 0

    def test_validate_workbook_with_formulas(self):
        """Test validation of workbook with formulas."""
        spec = self.spec_engine.create_sample_spec("basic")
        spec = self.spec_engine.get_spec()

        result = self.excel_engine.generate_workbook(spec)
        workbook_bytes = self.excel_engine.get_workbook_bytes()

        val_result = self.validation_engine.validate_workbook_bytes(workbook_bytes)
        # Should not have critical errors
        critical_errors = [e for e in val_result.errors if "REF" in e or "NAME" in e]
        assert len(critical_errors) == 0

    def test_validate_specification_valid(self):
        """Test validating a valid specification."""
        spec_dict = {
            "title": "Test Workbook",
            "description": "A test",
            "design_theme": "Modern Professional",
            "currency": "USD",
            "target_platform": "excel",
            "sample_data_rows": 10,
            "user_instructions": "Test",
            "worksheets": [
                {
                    "name": "Sheet1",
                    "purpose": "Test sheet",
                    "columns": [
                        {"name": "A", "data_type": "text"},
                        {"name": "B", "data_type": "number", "formula": "=SUM(A:A)"},
                    ],
                    "charts": [],
                    "tables": [],
                    "kpis": [],
                }
            ]
        }

        result = validate_json_spec(spec_dict)
        assert result.is_valid

    def test_validate_specification_invalid(self):
        """Test validating an invalid specification."""
        # Missing title
        spec_dict = {
            "description": "A test",
            "worksheets": []
        }

        result = validate_json_spec(spec_dict)
        assert not result.is_valid
        assert any("title" in e.lower() for e in result.errors)

    def test_validate_duplicate_sheet_names(self):
        """Test validation catches duplicate sheet names."""
        spec_dict = {
            "title": "Test",
            "worksheets": [
                {"name": "Sheet1", "purpose": "Test", "columns": [{"name": "A", "data_type": "text"}]},
                {"name": "Sheet1", "purpose": "Test2", "columns": [{"name": "B", "data_type": "text"}]},
            ]
        }

        result = validate_json_spec(spec_dict)
        assert not result.is_valid
        assert any("duplicate" in e.lower() for e in result.errors)

    def test_validate_duplicate_column_names(self):
        """Test validation catches duplicate column names."""
        spec_dict = {
            "title": "Test",
            "worksheets": [
                {
                    "name": "Sheet1",
                    "purpose": "Test",
                    "columns": [
                        {"name": "ColA", "data_type": "text"},
                        {"name": "ColA", "data_type": "number"},
                    ],
                }
            ]
        }

        result = validate_json_spec(spec_dict)
        assert not result.is_valid
        assert any("duplicate" in e.lower() for e in result.errors)

    def test_validate_invalid_formula(self):
        """Test validation catches invalid formulas in spec."""
        spec_dict = {
            "title": "Test",
            "worksheets": [
                {
                    "name": "Sheet1",
                    "purpose": "Test",
                    "columns": [
                        {"name": "A", "data_type": "text"},
                        {"name": "B", "data_type": "formula", "formula": "=INVALIDFUNC()"},
                    ],
                }
            ]
        }

        result = validate_json_spec(spec_dict)
        # Should have warnings about unrecognized function but still be valid
        # Or might be invalid if strict
        assert not result.is_valid or len(result.warnings) > 0

    def test_generated_vs_spec_validation(self):
        """Test validation of generated workbook against spec."""
        spec = self.spec_engine.get_spec()
        result = self.excel_engine.generate_workbook(spec)
        workbook_bytes = self.excel_engine.get_workbook_bytes()

        val_result = self.validation_engine.validate_generated_vs_spec(workbook_bytes, spec)
        # Basic spec should match generated workbook
        missing_sheet_errors = [e for e in val_result.errors if "missing" in e.lower()]
        assert len(missing_sheet_errors) == 0

    def test_validation_report_generation(self):
        """Test validation report generation."""
        from utils.validators import ValidationResult

        result = ValidationResult(is_valid=False, errors=["Error 1"], warnings=["Warning 1"])

        report = self.validation_engine.generate_validation_report(result, format='text')
        assert "FAIL" in report
        assert "Error 1" in report
        assert "Warning 1" in report

        json_report = self.validation_engine.generate_validation_report(result, format='json')
        assert "valid" in json_report
        assert "false" in json_report.lower()


if __name__ == "__main__":
    pytest.main([__file__, "-v"])