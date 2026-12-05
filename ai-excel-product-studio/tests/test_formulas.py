"""
Tests for formula engine functionality.
"""

import pytest

from engines import create_formula_engine, FormulaEngine, FormulaCategory
from utils.validators import FormulaValidator, ValidationResult


class TestFormulaEngine:
    """Test formula engine functionality."""

    def setup_method(self):
        self.formula_engine = create_formula_engine()
        self.validator = FormulaValidator()

    def test_get_template(self):
        """Test getting formula templates."""
        template = self.formula_engine.get_template("SUM")
        assert template is not None
        assert template.name == "SUM"
        assert template.category == FormulaCategory.MATH

        # Test case insensitive
        template = self.formula_engine.get_template("sum")
        assert template is not None

        # Test unknown template
        template = self.formula_engine.get_template("UNKNOWN")
        assert template is None

    def test_list_templates(self):
        """Test listing templates."""
        all_templates = self.formula_engine.list_templates()
        assert len(all_templates) > 20

        math_templates = self.formula_engine.list_templates(FormulaCategory.MATH)
        assert len(math_templates) > 0
        assert all(t.category == FormulaCategory.MATH for t in math_templates)

    def test_build_formula(self):
        """Test building formulas from templates."""
        # Simple formula
        formula = self.formula_engine.build_formula("SUM", {"range": "A1:A10"})
        assert formula == "=SUM(A1:A10)"

        # Formula with multiple parameters
        formula = self.formula_engine.build_formula("SUMIF", {
            "criteria_range": "B1:B10",
            "criteria": "Sales",
            "sum_range": "C1:C10"
        })
        assert formula == "=SUMIF(B1:B10, \"Sales\", C1:C10)"

        # Formula with default parameter
        formula = self.formula_engine.build_formula("VLOOKUP", {
            "lookup_value": "A2",
            "table_array": "B:C",
            "col_index_num": 2
        })
        assert "FALSE" in formula  # range_lookup defaults to FALSE

    def test_build_formula_missing_required(self):
        """Test building formula with missing required parameter."""
        with pytest.raises(ValueError):
            self.formula_engine.build_formula("SUMIF", {"criteria_range": "A:A"})

    def test_validate_formula_valid(self):
        """Test validating valid formulas."""
        formulas = [
            "=SUM(A1:A10)",
            "=IF(A1>10, \"High\", \"Low\")",
            "=VLOOKUP(A2, B:C, 2, FALSE)",
            "=SUMIF(B:B, \"Sales\", C:C)",
            "=AVERAGE(C2:C100)",
            "=IFERROR(VLOOKUP(A2, B:C, 2, FALSE), \"Not Found\")",
        ]

        for formula in formulas:
            result = self.validator.validate_formula(formula)
            assert result.is_valid, f"Formula should be valid: {formula}, errors: {result.errors}"

    def test_validate_formula_invalid(self):
        """Test validating invalid formulas."""
        # Mismatched parentheses
        result = self.validator.validate_formula("=SUM(A1:A10")
        assert not result.is_valid
        assert any("parentheses" in e for e in result.errors)

        # Dangerous function
        result = self.validator.validate_formula("=EVALUATE(A1)")
        assert not result.is_valid
        assert any("Dangerous" in e for e in result.errors)

    def test_validate_formula_warnings(self):
        """Test formula warnings."""
        # Unrecognized function
        result = self.validator.validate_formula("=MYCUSTOMFUNC(A1)")
        # Should have warning but still be valid
        assert result.is_valid
        assert any("Unrecognized" in w for w in result.warnings)

    def test_validate_formulas_batch(self):
        """Test batch formula validation."""
        formulas = {
            "A1": "=SUM(B1:B10)",
            "B1": "=IFERROR(VLOOKUP(C1, D:E, 2, FALSE), 0)",
            "C1": "=INVALIDFUNC()",  # This will generate warning
        }

        result = self.validator.validate_formulas_batch(formulas)
        assert result.is_valid  # No errors, only warnings
        assert len(result.warnings) > 0

    def test_suggest_formulas_for_column(self):
        """Test formula suggestions for columns."""
        # Running total
        suggestions = self.formula_engine.suggest_formulas_for_column(
            "Running Total", "currency", ["Amount"], {}
        )
        assert len(suggestions) > 0
        assert any("SUM" in s["formula"] for s in suggestions)

        # Percentage
        suggestions = self.formula_engine.suggest_formulas_for_column(
            "Percentage", "percentage", ["Amount"], {}
        )
        assert len(suggestions) > 0

        # Status column
        suggestions = self.formula_engine.suggest_formulas_for_column(
            "Status", "text", ["Amount"], {}
        )
        assert len(suggestions) > 0

    def test_generate_kpi_formulas(self):
        """Test KPI formula generation."""
        kpi_defs = [
            {"type": "sum", "column": "C", "label": "Total Revenue"},
            {"type": "count", "column": "A", "label": "Record Count"},
            {"type": "average", "column": "D", "label": "Average"},
            {"type": "countif", "column": "B", "criteria": "\"Active\"", "label": "Active Count"},
            {"type": "sumif", "column": "C", "criteria_range": "B:B", "criteria": "\"Sales\"", "label": "Sales Total"},
        ]

        formulas = self.formula_engine.generate_kpi_formulas("Data", "A1:C100", kpi_defs)

        assert len(formulas) == 5
        assert formulas[0]["formula"] == "=SUM(Data!C:C)"
        assert formulas[1]["formula"] == "=COUNTA(Data!A:A)"
        assert formulas[2]["formula"] == "=AVERAGE(Data!D:D)"
        assert "COUNTIF" in formulas[3]["formula"]
        assert "SUMIF" in formulas[4]["formula"]


if __name__ == "__main__":
    pytest.main([__file__, "-v"])