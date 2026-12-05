"""
Specification Engine for AI Excel Product Studio.
Handles workbook specification creation, validation, and transformation.
"""

import json
import copy
from typing import Dict, Any, List, Optional, Union
from dataclasses import dataclass, asdict
from pathlib import Path

from utils.validators import (
    WorkbookSpec, WorksheetSpec, ColumnSpec, DataType, ChartType,
    validate_json_spec, WorkbookSpecValidator, ValidationResult
)
from utils.helpers import sanitize_sheet_name


@dataclass
class SpecOperation:
    """Represents a single specification modification operation."""
    operation: str  # add, modify, delete, reorder
    target_type: str  # worksheet, column, chart, table, kpi, table
    target_name: str
    details: Dict[str, Any]
    worksheet: Optional[str] = None


class SpecificationEngine:
    """Engine for creating and manipulating workbook specifications."""

    def __init__(self):
        self.spec: Optional[WorkbookSpec] = None
        self.history: List[Dict[str, Any]] = []  # For undo functionality

    def create_from_dict(self, data: Dict[str, Any]) -> ValidationResult:
        """Create a specification from a dictionary."""
        result = validate_json_spec(data)
        if result.is_valid:
            self.spec = WorkbookSpec(**data)
            self.history = [copy.deepcopy(data)]
        return result

    def create_from_ai_response(self, ai_response) -> ValidationResult:
        """Create specification from AI engine response."""
        if not ai_response.success:
            return ValidationResult(
                is_valid=False,
                errors=[ai_response.error or "AI generation failed"],
                warnings=[]
            )

        data = ai_response.data
        if isinstance(data, dict) and "text" in data:
            try:
                import json
                text = data["text"]
                start = text.find("{")
                end = text.rfind("}") + 1
                if start >= 0 and end > start:
                    data = json.loads(text[start:end])
                else:
                    return ValidationResult(
                        is_valid=False,
                        errors=["No valid JSON in AI response"],
                        warnings=[]
                    )
            except json.JSONDecodeError:
                return ValidationResult(
                    is_valid=False,
                    errors=["Failed to parse JSON from AI response"],
                    warnings=[]
                )

        return self.create_from_dict(data)

    def get_spec(self) -> Optional[WorkbookSpec]:
        """Get the current specification."""
        return self.spec

    def get_spec_dict(self) -> Dict[str, Any]:
        """Get the current specification as dictionary."""
        if self.spec:
            return self.spec.model_dump()
        return {}

    def validate_current(self) -> ValidationResult:
        """Validate the current specification."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )
        return WorkbookSpecValidator.validate_spec(self.spec)

    def update_workbook_properties(self, **kwargs) -> ValidationResult:
        """Update workbook-level properties."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        self._save_history()

        allowed_fields = {
            'title', 'description', 'design_theme', 'currency',
            'target_platform', 'sample_data_rows', 'user_instructions', 'metadata'
        }

        for key, value in kwargs.items():
            if key in allowed_fields and hasattr(self.spec, key):
                setattr(self.spec, key, value)

        return self.validate_current()

    def add_worksheet(self, worksheet_spec: 'WorksheetSpec', position: int = -1) -> ValidationResult:
        """Add a new worksheet to the specification."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        self._save_history()

        # Sanitize name
        worksheet_spec.name = sanitize_sheet_name(worksheet_spec.name)

        # Check for duplicate names
        existing_names = {ws.name for ws in self.spec.worksheets}
        if worksheet_spec.name in existing_names:
            base_name = worksheet_spec.name
            counter = 1
            while f"{base_name}_{counter}" in existing_names:
                counter += 1
            worksheet_spec.name = f"{base_name}_{counter}"

        if position < 0 or position >= len(self.spec.worksheets):
            self.spec.worksheets.append(worksheet_spec)
        else:
            self.spec.worksheets.insert(position, worksheet_spec)

        return self.validate_current()

    def remove_worksheet(self, worksheet_name: str) -> ValidationResult:
        """Remove a worksheet from the specification."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        self._save_history()

        self.spec.worksheets = [ws for ws in self.spec.worksheets if ws.name != worksheet_name]

        if not self.spec.worksheets:
            # Create a default empty worksheet
            from utils.validators import WorksheetSpec, ColumnSpec, DataType
            default_ws = WorksheetSpec(
                name="Sheet1",
                purpose="Default worksheet",
                columns=[ColumnSpec(name="Item", data_type=DataType.TEXT)]
            )
            self.spec.worksheets.append(default_ws)

        return self.validate_current()

    def reorder_worksheets(self, new_order: List[str]) -> ValidationResult:
        """Reorder worksheets according to the provided name list."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        self._save_history()

        name_to_ws = {ws.name: ws for ws in self.spec.worksheets}
        new_worksheets = []

        for name in new_order:
            if name in name_to_ws:
                new_worksheets.append(name_to_ws[name])

        # Add any worksheets not in the new order (shouldn't happen but safe)
        for ws in self.spec.worksheets:
            if ws.name not in new_order:
                new_worksheets.append(ws)

        self.spec.worksheets = new_worksheets
        return self.validate_current()

    def update_worksheet(self, worksheet_name: str, **kwargs) -> ValidationResult:
        """Update worksheet properties."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        allowed_fields = {
            'purpose', 'freeze_pane', 'tab_color', 'protection', 'navigation_links'
        }

        for key, value in kwargs.items():
            if key in allowed_fields and hasattr(ws, key):
                setattr(ws, key, value)

        # Handle name change separately (with sanitization)
        if 'name' in kwargs:
            new_name = sanitize_sheet_name(kwargs['name'])
            if new_name != ws.name:
                existing = {w.name for w in self.spec.worksheets if w != ws}
                if new_name in existing:
                    return ValidationResult(
                        is_valid=False,
                        errors=[f"Worksheet name '{new_name}' already exists"],
                        warnings=[]
                    )
                ws.name = new_name

        return self.validate_current()

    def add_column(self, worksheet_name: str, column_spec: 'ColumnSpec') -> ValidationResult:
        """Add a column to a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        # Check for duplicate column name
        existing_names = {col.name for col in ws.columns}
        if column_spec.name in existing_names:
            return ValidationResult(
                is_valid=False,
                errors=[f"Column '{column_spec.name}' already exists in worksheet '{worksheet_name}'"],
                warnings=[]
            )

        ws.columns.append(column_spec)
        return self.validate_current()

    def remove_column(self, worksheet_name: str, column_name: str) -> ValidationResult:
        """Remove a column from a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        ws.columns = [col for col in ws.columns if col.name != column_name]
        return self.validate_current()

    def update_column(self, worksheet_name: str, column_name: str, **kwargs) -> ValidationResult:
        """Update a column's properties."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        col = next((c for c in ws.columns if c.name == column_name), None)
        if not col:
            return ValidationResult(
                is_valid=False,
                errors=[f"Column '{column_name}' not found in worksheet '{worksheet_name}'"],
                warnings=[]
            )

        self._save_history()

        allowed_fields = {
            'data_type', 'description', 'formula', 'validation',
            'conditional_formatting', 'width', 'format_string'
        }

        for key, value in kwargs.items():
            if key in allowed_fields and hasattr(col, key):
                setattr(col, key, value)

        # Handle name change
        if 'name' in kwargs:
            new_name = kwargs['name'].strip()
            existing = {c.name for c in ws.columns if c != col}
            if new_name in existing:
                return ValidationResult(
                    is_valid=False,
                    errors=[f"Column name '{new_name}' already exists"],
                    warnings=[]
                )
            col.name = new_name

        return self.validate_current()

    def reorder_columns(self, worksheet_name: str, new_order: List[str]) -> ValidationResult:
        """Reorder columns in a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        name_to_col = {col.name: col for col in ws.columns}
        new_columns = []

        for name in new_order:
            if name in name_to_col:
                new_columns.append(name_to_col[name])

        for col in ws.columns:
            if col.name not in new_order:
                new_columns.append(col)

        ws.columns = new_columns
        return self.validate_current()

    def add_chart(self, worksheet_name: str, chart_spec: Dict[str, Any]) -> ValidationResult:
        """Add a chart to a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        # Ensure required fields
        required = ['type', 'title', 'data_range']
        for field in required:
            if field not in chart_spec:
                return ValidationResult(
                    is_valid=False,
                    errors=[f"Chart missing required field: {field}"],
                    warnings=[]
                )

        ws.charts.append(chart_spec)
        return self.validate_current()

    def remove_chart(self, worksheet_name: str, chart_index: int) -> ValidationResult:
        """Remove a chart from a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        if 0 <= chart_index < len(ws.charts):
            self._save_history()
            ws.charts.pop(chart_index)
        else:
            return ValidationResult(
                is_valid=False,
                errors=[f"Chart index {chart_index} out of range"],
                warnings=[]
            )

        return self.validate_current()

    def add_table(self, worksheet_name: str, table_spec: Dict[str, Any]) -> ValidationResult:
        """Add a table to a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        if 'name' not in table_spec:
            return ValidationResult(
                is_valid=False,
                errors=["Table missing required field: name"],
                warnings=[]
            )

        # Check for duplicate table names across all worksheets
        all_table_names = set()
        for w in self.spec.worksheets:
            for t in w.tables:
                all_table_names.add(t.get('name', ''))

        if table_spec['name'] in all_table_names:
            return ValidationResult(
                is_valid=False,
                errors=[f"Table name '{table_spec['name']}' already exists in workbook"],
                warnings=[]
            )

        ws.tables.append(table_spec)
        return self.validate_current()

    def add_kpi(self, worksheet_name: str, kpi_spec: Dict[str, Any]) -> ValidationResult:
        """Add a KPI to a worksheet."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        ws = self._find_worksheet(worksheet_name)
        if not ws:
            return ValidationResult(
                is_valid=False,
                errors=[f"Worksheet '{worksheet_name}' not found"],
                warnings=[]
            )

        self._save_history()

        required = ['name', 'label', 'formula', 'format']
        for field in required:
            if field not in kpi_spec:
                return ValidationResult(
                    is_valid=False,
                    errors=[f"KPI missing required field: {field}"],
                    warnings=[]
                )

        ws.kpis.append(kpi_spec)
        return self.validate_current()

    def apply_editing_plan(self, operations: List[Dict[str, Any]]) -> ValidationResult:
        """Apply a batch of editing operations from an AI editing plan."""
        if not self.spec:
            return ValidationResult(
                is_valid=False,
                errors=["No specification loaded"],
                warnings=[]
            )

        self._save_history()

        result = ValidationResult(is_valid=True, errors=[], warnings=[])

        for op in operations:
            try:
                op_result = self._apply_single_operation(op)
                if not op_result.is_valid:
                    result.is_valid = False
                    result.errors.extend(op_result.errors)
                result.warnings.extend(op_result.warnings)
            except Exception as e:
                result.is_valid = False
                result.errors.append(f"Operation failed: {op.get('operation', 'unknown')}: {str(e)}")

        # Final validation
        final_result = self.validate_current()
        result.is_valid = result.is_valid and final_result.is_valid
        result.errors.extend(final_result.errors)
        result.warnings.extend(final_result.warnings)

        return result

    def _apply_single_operation(self, op: Dict[str, Any]) -> ValidationResult:
        """Apply a single editing operation."""
        operation = op.get('operation')
        target = op.get('target')
        details = op.get('details', {})

        if operation == 'add_worksheet':
            from utils.validators import WorksheetSpec
            ws_spec = WorksheetSpec(**details)
            return self.add_worksheet(ws_spec)

        elif operation == 'modify_worksheet':
            return self.update_worksheet(target, **details)

        elif operation == 'add_column':
            from utils.validators import ColumnSpec
            ws_name = details.pop('worksheet', target)
            col_spec = ColumnSpec(**details)
            return self.add_column(ws_name, col_spec)

        elif operation == 'add_formula':
            ws_name = details.pop('worksheet', target)
            col_name = details.pop('column')
            formula = details.pop('formula')
            return self.update_column(ws_name, col_name, formula=formula)

        elif operation == 'add_validation':
            ws_name = details.pop('worksheet', target)
            col_name = details.pop('column')
            return self.update_column(ws_name, col_name, validation=details)

        elif operation == 'add_conditional_formatting':
            ws_name = details.pop('worksheet', target)
            col_name = details.pop('column')
            return self.update_column(ws_name, col_name, conditional_formatting=details.get('rules', []))

        elif operation == 'add_chart':
            return self.add_chart(target, details)

        elif operation == 'add_table':
            return self.add_table(target, details)

        elif operation == 'add_kpi':
            return self.add_kpi(target, details)

        elif operation == 'set_tab_color':
            return self.update_worksheet(target, tab_color=details.get('color'))

        elif operation == 'freeze_panes':
            return self.update_worksheet(target, freeze_pane=details.get('cell'))

        elif operation == 'add_protection':
            return self.update_worksheet(target, protection=details)

        elif operation == 'add_navigation':
            ws = self._find_worksheet(target)
            if ws:
                self._save_history()
                ws.navigation_links.extend(details.get('links', []))
                return self.validate_current()

        return ValidationResult(
            is_valid=False,
            errors=[f"Unknown operation: {operation}"],
            warnings=[]
        )

    def _find_worksheet(self, name: str) -> Optional['WorksheetSpec']:
        """Find a worksheet by name."""
        if not self.spec:
            return None
        return next((ws for ws in self.spec.worksheets if ws.name == name), None)

    def _save_history(self):
        """Save current state to history for undo."""
        if self.spec:
            self.history.append(copy.deepcopy(self.spec.model_dump()))
            # Keep only last 20 states
            if len(self.history) > 20:
                self.history.pop(0)

    def undo(self) -> ValidationResult:
        """Undo the last operation."""
        if len(self.history) <= 1:
            return ValidationResult(
                is_valid=False,
                errors=["Nothing to undo"],
                warnings=[]
            )

        self.history.pop()  # Remove current state
        previous_state = self.history[-1]  # Get previous state

        result = self.create_from_dict(previous_state)
        if result.is_valid:
            self.history.pop()  # Remove the duplicate we just added
            self.history.append(previous_state)

        return result

    def can_undo(self) -> bool:
        """Check if undo is available."""
        return len(self.history) > 1

    def export_spec(self, filepath: Union[str, Path]) -> bool:
        """Export specification to JSON file."""
        if not self.spec:
            return False

        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(self.spec.model_dump(), f, indent=2, default=str)
            return True
        except Exception:
            return False

    def import_spec(self, filepath: Union[str, Path]) -> ValidationResult:
        """Import specification from JSON file."""
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                data = json.load(f)
            return self.create_from_dict(data)
        except Exception as e:
            return ValidationResult(
                is_valid=False,
                errors=[f"Failed to import specification: {str(e)}"],
                warnings=[]
            )

    def create_sample_spec(self, template: str = "basic") -> ValidationResult:
        """Create a sample specification for testing."""
        templates = {
            "basic": self._create_basic_template,
            "financial": self._create_financial_template,
            "inventory": self._create_inventory_template,
            "project": self._create_project_template,
            "sales": self._create_sales_template,
        }

        if template not in templates:
            return ValidationResult(
                is_valid=False,
                errors=[f"Unknown template: {template}"],
                warnings=[]
            )

        return templates[template]()

    def _create_basic_template(self) -> ValidationResult:
        """Create a basic sample workbook."""
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        spec = WorkbookSpec(
            title="Sample Workbook",
            description="A basic sample workbook for testing",
            design_theme="Modern Professional",
            currency="USD",
            target_platform="excel",
            sample_data_rows=10,
            user_instructions="Enter data in the Input sheet. Results will calculate automatically.",
            worksheets=[
                WorksheetSpec(
                    name="Input",
                    purpose="Data entry sheet",
                    columns=[
                        ColumnSpec(name="Date", data_type=DataType.DATE, description="Entry date"),
                        ColumnSpec(name="Category", data_type=DataType.DROPDOWN, description="Category",
                                   validation={"type": "list", "options": ["Sales", "Expenses", "Other"]}),
                        ColumnSpec(name="Description", data_type=DataType.TEXT, description="Item description"),
                        ColumnSpec(name="Amount", data_type=DataType.CURRENCY, description="Amount"),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, description="Status",
                                   validation={"type": "list", "options": ["Pending", "Approved", "Rejected"]}),
                    ],
                    freeze_pane="A2",
                    tab_color="4472C4",
                ),
                WorksheetSpec(
                    name="Summary",
                    purpose="Summary dashboard",
                    columns=[
                        ColumnSpec(name="Category", data_type=DataType.TEXT, description="Category"),
                        ColumnSpec(name="Total", data_type=DataType.CURRENCY, description="Total amount",
                                   formula='=SUMIF(Input!B:B, A2, Input!D:D)'),
                        ColumnSpec(name="Count", data_type=DataType.NUMBER, description="Item count",
                                   formula='=COUNTIF(Input!B:B, A2)'),
                    ],
                    charts=[{
                        "type": "pie",
                        "title": "Amount by Category",
                        "data_range": "A1:B4",
                        "category_range": "A2:A4",
                        "value_range": "B2:B4",
                    }],
                    tab_color="ED7D31",
                ),
            ]
        )

        self.spec = spec
        self.history = [spec.model_dump()]
        return ValidationResult(is_valid=True, errors=[], warnings=[])

    def _create_financial_template(self) -> ValidationResult:
        """Create a financial tracking workbook."""
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        spec = WorkbookSpec(
            title="Financial Tracker",
            description="Track income, expenses, and budgets with automated calculations",
            design_theme="Navy Blue",
            currency="USD",
            target_platform="excel",
            sample_data_rows=15,
            user_instructions=(
                "1. Enter transactions in the Transactions sheet\n"
                "2. Set budgets in the Budget sheet\n"
                "3. View summary in Dashboard sheet\n"
                "4. Categories can be customized in Settings"
            ),
            worksheets=[
                WorksheetSpec(
                    name="Transactions",
                    purpose="Record all financial transactions",
                    columns=[
                        ColumnSpec(name="Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Type", data_type=DataType.DROPDOWN, width=12,
                                   validation={"type": "list", "options": ["Income", "Expense", "Transfer"]}),
                        ColumnSpec(name="Category", data_type=DataType.DROPDOWN, width=18,
                                   validation={"type": "list", "options": ["Salary", "Freelance", "Investments", "Rent", "Utilities", "Food", "Transport", "Entertainment", "Other"]}),
                        ColumnSpec(name="Account", data_type=DataType.DROPDOWN, width=15,
                                   validation={"type": "list", "options": ["Checking", "Savings", "Credit Card", "Cash", "Investment"]}),
                        ColumnSpec(name="Description", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Amount", data_type=DataType.CURRENCY, width=14),
                        ColumnSpec(name="Balance", data_type=DataType.CURRENCY, width=14,
                                   formula='=IF(ROW()=2, F2, G1+IF(B2="Income", F2, IF(B2="Expense", -F2, F2)))'),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=12,
                                   validation={"type": "list", "options": ["Cleared", "Pending", "Reconciled"]}),
                    ],
                    freeze_pane="A2",
                    tab_color="1F4E79",
                    tables=[{
                        "name": "TransactionsTable",
                        "range": "A1:H100",
                        "columns": [
                            {"name": "Date", "type": "date"},
                            {"name": "Type", "type": "text"},
                            {"name": "Category", "type": "text"},
                            {"name": "Account", "type": "text"},
                            {"name": "Description", "type": "text"},
                            {"name": "Amount", "type": "currency"},
                            {"name": "Balance", "type": "currency"},
                            {"name": "Status", "type": "text"},
                        ]
                    }],
                ),
                WorksheetSpec(
                    name="Budget",
                    purpose="Set monthly budgets by category",
                    columns=[
                        ColumnSpec(name="Category", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Monthly Budget", data_type=DataType.CURRENCY, width=18),
                        ColumnSpec(name="Actual Spent", data_type=DataType.CURRENCY, width=18,
                                   formula='=SUMIF(Transactions!C:C, A2, Transactions!F:F)'),
                        ColumnSpec(name="Remaining", data_type=DataType.CURRENCY, width=18,
                                   formula='=B2-C2'),
                        ColumnSpec(name="Status", data_type=DataType.FORMULA, width=15,
                                   formula='=IF(D2<0, "Over Budget", IF(D2<B2*0.1, "Near Limit", "On Track"))'),
                    ],
                    charts=[{
                        "type": "bar",
                        "title": "Budget vs Actual",
                        "data_range": "A1:D10",
                        "category_range": "A2:A10",
                        "series": [{"name": "Budget", "range": "B2:B10"}, {"name": "Actual", "range": "C2:C10"}],
                    }],
                    conditional_formatting=[{
                        "range": "E2:E20",
                        "type": "cell_value",
                        "operator": "equal",
                        "value": "Over Budget",
                        "format": {"fill": {"color": "FFC7CE"}, "font": {"color": "9C0006"}},
                    }],
                    tab_color="2E75B6",
                ),
                WorksheetSpec(
                    name="Dashboard",
                    purpose="Financial overview and KPIs",
                    columns=[
                        ColumnSpec(name="Metric", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Value", data_type=DataType.CURRENCY, width=18),
                        ColumnSpec(name="Period", data_type=DataType.TEXT, width=15),
                    ],
                    kpis=[
                        {"name": "total_income", "label": "Total Income", "formula": '=SUMIF(Transactions!B:B, "Income", Transactions!F:F)', "format": "currency"},
                        {"name": "total_expenses", "label": "Total Expenses", "formula": '=SUMIF(Transactions!B:B, "Expense", Transactions!F:F)', "format": "currency"},
                        {"name": "net_savings", "label": "Net Savings", "formula": '=B2-B3', "format": "currency"},
                        {"name": "savings_rate", "label": "Savings Rate", "formula": '=IF(B2>0, B4/B2, 0)', "format": "percentage"},
                    ],
                    charts=[{
                        "type": "line",
                        "title": "Monthly Income vs Expenses",
                        "data_range": "A1:C13",
                    }, {
                        "type": "doughnut",
                        "title": "Expense Breakdown",
                        "data_range": "E1:F10",
                    }],
                    tab_color="548235",
                ),
                WorksheetSpec(
                    name="Settings",
                    purpose="Customize categories and accounts",
                    columns=[
                        ColumnSpec(name="Setting", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Value", data_type=DataType.TEXT, width=40),
                    ],
                    tab_color="7030A0",
                ),
            ]
        )

        self.spec = spec
        self.history = [spec.model_dump()]
        return ValidationResult(is_valid=True, errors=[], warnings=[])

    def _create_inventory_template(self) -> ValidationResult:
        """Create an inventory management workbook."""
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        spec = WorkbookSpec(
            title="Inventory Manager",
            description="Track inventory levels, suppliers, and reorder points",
            design_theme="Sage Green",
            currency="USD",
            target_platform="excel",
            sample_data_rows=20,
            user_instructions=(
                "1. Add products in the Products sheet\n"
                "2. Record stock movements in Movements sheet\n"
                "3. Set reorder points to get low stock alerts\n"
                "4. Manage suppliers in Suppliers sheet"
            ),
            worksheets=[
                WorksheetSpec(
                    name="Products",
                    purpose="Product master list",
                    columns=[
                        ColumnSpec(name="SKU", data_type=DataType.TEXT, width=15),
                        ColumnSpec(name="Product Name", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Category", data_type=DataType.DROPDOWN, width=18,
                                   validation={"type": "list", "options": ["Electronics", "Clothing", "Home", "Sports", "Books", "Other"]}),
                        ColumnSpec(name="Supplier", data_type=DataType.DROPDOWN, width=20),
                        ColumnSpec(name="Unit Cost", data_type=DataType.CURRENCY, width=12),
                        ColumnSpec(name="Sale Price", data_type=DataType.CURRENCY, width=12),
                        ColumnSpec(name="Current Stock", data_type=DataType.NUMBER, width=14,
                                   formula='=IFERROR(VLOOKUP(A2, Movements!A:E, 5, FALSE), 0)'),
                        ColumnSpec(name="Reorder Point", data_type=DataType.NUMBER, width=14),
                        ColumnSpec(name="Reorder Qty", data_type=DataType.NUMBER, width=12),
                        ColumnSpec(name="Status", data_type=DataType.FORMULA, width=15,
                                   formula='=IF(G2<=H2, "REORDER", IF(G2<=H2*1.5, "Low Stock", "OK"))'),
                    ],
                    conditional_formatting=[{
                        "range": "J2:J100",
                        "type": "cell_value",
                        "operator": "equal",
                        "value": "REORDER",
                        "format": {"fill": {"color": "FFC7CE"}, "font": {"color": "9C0006", "bold": True}},
                    }, {
                        "range": "J2:J100",
                        "type": "cell_value",
                        "operator": "equal",
                        "value": "Low Stock",
                        "format": {"fill": {"color": "FFEB9C"}, "font": {"color": "9C6500"}},
                    }],
                    tab_color="548235",
                    tables=[{
                        "name": "ProductsTable",
                        "range": "A1:J100",
                        "columns": [
                            {"name": "SKU", "type": "text"},
                            {"name": "Product Name", "type": "text"},
                            {"name": "Category", "type": "text"},
                            {"name": "Supplier", "type": "text"},
                            {"name": "Unit Cost", "type": "currency"},
                            {"name": "Sale Price", "type": "currency"},
                            {"name": "Current Stock", "type": "number"},
                            {"name": "Reorder Point", "type": "number"},
                            {"name": "Reorder Qty", "type": "number"},
                            {"name": "Status", "type": "text"},
                        ]
                    }],
                ),
                WorksheetSpec(
                    name="Movements",
                    purpose="Stock movements log",
                    columns=[
                        ColumnSpec(name="Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="SKU", data_type=DataType.DROPDOWN, width=15),
                        ColumnSpec(name="Type", data_type=DataType.DROPDOWN, width=12,
                                   validation={"type": "list", "options": ["Purchase", "Sale", "Return", "Adjustment"]}),
                        ColumnSpec(name="Quantity", data_type=DataType.NUMBER, width=12),
                        ColumnSpec(name="Running Total", data_type=DataType.NUMBER, width=14,
                                   formula='=IFERROR(SUMIF($B$2:B2, B2, $D$2:D2), 0)'),
                        ColumnSpec(name="Reference", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Notes", data_type=DataType.TEXT, width=30),
                    ],
                    tab_color="7030A0",
                ),
                WorksheetSpec(
                    name="Suppliers",
                    purpose="Supplier information",
                    columns=[
                        ColumnSpec(name="Supplier Name", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Contact Person", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Email", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Phone", data_type=DataType.TEXT, width=18),
                        ColumnSpec(name="Address", data_type=DataType.TEXT, width=40),
                        ColumnSpec(name="Payment Terms", data_type=DataType.TEXT, width=15),
                        ColumnSpec(name="Lead Time (days)", data_type=DataType.NUMBER, width=15),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=12,
                                   validation={"type": "list", "options": ["Active", "Inactive", "On Hold"]}),
                    ],
                    tab_color="ED7D31",
                ),
                WorksheetSpec(
                    name="Reorder Alerts",
                    purpose="Automated reorder notifications",
                    columns=[
                        ColumnSpec(name="SKU", data_type=DataType.TEXT, width=15),
                        ColumnSpec(name="Product Name", data_type=DataType.TEXT, width=30,
                                   formula='=VLOOKUP(A2, Products!A:B, 2, FALSE)'),
                        ColumnSpec(name="Current Stock", data_type=DataType.NUMBER, width=14,
                                   formula='=VLOOKUP(A2, Products!A:G, 7, FALSE)'),
                        ColumnSpec(name="Reorder Point", data_type=DataType.NUMBER, width=14,
                                   formula='=VLOOKUP(A2, Products!A:H, 8, FALSE)'),
                        ColumnSpec(name="Reorder Qty", data_type=DataType.NUMBER, width=12,
                                   formula='=VLOOKUP(A2, Products!A:I, 9, FALSE)'),
                        ColumnSpec(name="Supplier", data_type=DataType.TEXT, width=20,
                                   formula='=VLOOKUP(A2, Products!A:D, 4, FALSE)'),
                        ColumnSpec(name="Priority", data_type=DataType.FORMULA, width=12,
                                   formula='=IF(C2<=D2, "HIGH", "MEDIUM")'),
                    ],
                    tab_color="C00000",
                ),
            ]
        )

        self.spec = spec
        self.history = [spec.model_dump()]
        return ValidationResult(is_valid=True, errors=[], warnings=[])

    def _create_project_template(self) -> ValidationResult:
        """Create a project management workbook."""
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        spec = WorkbookSpec(
            title="Project Tracker",
            description="Manage projects, tasks, timelines, and resources",
            design_theme="Lavender",
            currency="USD",
            target_platform="excel",
            sample_data_rows=15,
            user_instructions=(
                "1. Define projects in Projects sheet\n"
                "2. Break down tasks in Tasks sheet\n"
                "3. Assign resources in Resources sheet\n"
                "4. Track progress in Dashboard"
            ),
            worksheets=[
                WorksheetSpec(
                    name="Projects",
                    purpose="Project overview",
                    columns=[
                        ColumnSpec(name="Project ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Project Name", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Client", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Start Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="End Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=15,
                                   validation={"type": "list", "options": ["Planning", "Active", "On Hold", "Completed", "Cancelled"]}),
                        ColumnSpec(name="Priority", data_type=DataType.DROPDOWN, width=12,
                                   validation={"type": "list", "options": ["Low", "Medium", "High", "Critical"]}),
                        ColumnSpec(name="Budget", data_type=DataType.CURRENCY, width=14),
                        ColumnSpec(name="Progress %", data_type=DataType.PERCENTAGE, width=12,
                                   formula='=IFERROR(AVERAGEIF(Tasks!B:B, A2, Tasks!H:H), 0)'),
                    ],
                    tab_color="7030A0",
                ),
                WorksheetSpec(
                    name="Tasks",
                    purpose="Task breakdown",
                    columns=[
                        ColumnSpec(name="Task ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Project", data_type=DataType.DROPDOWN, width=20),
                        ColumnSpec(name="Task Name", data_type=DataType.TEXT, width=35),
                        ColumnSpec(name="Assignee", data_type=DataType.DROPDOWN, width=20),
                        ColumnSpec(name="Start Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Due Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=15,
                                   validation={"type": "list", "options": ["Not Started", "In Progress", "Review", "Done", "Blocked"]}),
                        ColumnSpec(name="Progress %", data_type=DataType.PERCENTAGE, width=12,
                                   validation={"type": "decimal", "min": 0, "max": 1}),
                        ColumnSpec(name="Hours Est.", data_type=DataType.NUMBER, width=10),
                        ColumnSpec(name="Hours Actual", data_type=DataType.NUMBER, width=10),
                    ],
                    conditional_formatting=[{
                        "range": "G2:G100",
                        "type": "cell_value",
                        "operator": "equal",
                        "value": "Overdue",
                        "format": {"fill": {"color": "FFC7CE"}, "font": {"color": "9C0006"}},
                    }],
                    tab_color="ED7D31",
                ),
                WorksheetSpec(
                    name="Resources",
                    purpose="Team members and resources",
                    columns=[
                        ColumnSpec(name="Resource ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Name", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Role", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Email", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Hourly Rate", data_type=DataType.CURRENCY, width=14),
                        ColumnSpec(name="Availability %", data_type=DataType.PERCENTAGE, width=14),
                        ColumnSpec(name="Skills", data_type=DataType.TEXT, width=40),
                    ],
                    tab_color="548235",
                ),
                WorksheetSpec(
                    name="Dashboard",
                    purpose="Project portfolio view",
                    columns=[
                        ColumnSpec(name="Metric", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Value", data_type=DataType.TEXT, width=20),
                    ],
                    kpis=[
                        {"name": "active_projects", "label": "Active Projects", "formula": '=COUNTIF(Projects!F:F, "Active")', "format": "number"},
                        {"name": "total_tasks", "label": "Total Tasks", "formula": '=COUNTA(Tasks!A:A)-1', "format": "number"},
                        {"name": "completed_tasks", "label": "Completed Tasks", "formula": '=COUNTIF(Tasks!G:G, "Done")', "format": "number"},
                        {"name": "overdue_tasks", "label": "Overdue Tasks", "formula": '=COUNTIFS(Tasks!F:F, "<"&TODAY(), Tasks!G:G, "<>Done")', "format": "number"},
                    ],
                    charts=[{
                        "type": "bar",
                        "title": "Projects by Status",
                        "data_range": "A1:B5",
                    }, {
                        "type": "pie",
                        "title": "Task Status Distribution",
                        "data_range": "D1:E6",
                    }],
                    tab_color="4472C4",
                ),
            ]
        )

        self.spec = spec
        self.history = [spec.model_dump()]
        return ValidationResult(is_valid=True, errors=[], warnings=[])

    def _create_sales_template(self) -> ValidationResult:
        """Create a sales tracking workbook."""
        from utils.validators import WorksheetSpec, ColumnSpec, DataType

        spec = WorkbookSpec(
            title="Sales Pipeline Tracker",
            description="Track leads, opportunities, and sales performance",
            design_theme="Rose Pink",
            currency="USD",
            target_platform="excel",
            sample_data_rows=20,
            user_instructions=(
                "1. Add leads in Leads sheet\n"
                "2. Convert qualified leads to Opportunities\n"
                "3. Track deals through pipeline stages\n"
                "4. View performance in Dashboard"
            ),
            worksheets=[
                WorksheetSpec(
                    name="Leads",
                    purpose="Lead capture and qualification",
                    columns=[
                        ColumnSpec(name="Lead ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Source", data_type=DataType.DROPDOWN, width=18,
                                   validation={"type": "list", "options": ["Website", "Referral", "Cold Call", "Email", "Social Media", "Event", "Other"]}),
                        ColumnSpec(name="Company", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Contact Name", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Email", data_type=DataType.TEXT, width=30),
                        ColumnSpec(name="Phone", data_type=DataType.TEXT, width=18),
                        ColumnSpec(name="Status", data_type=DataType.DROPDOWN, width=18,
                                   validation={"type": "list", "options": ["New", "Contacted", "Qualified", "Unqualified", "Converted"]}),
                        ColumnSpec(name="Score", data_type=DataType.NUMBER, width=10,
                                   validation={"type": "whole", "min": 0, "max": 100}),
                        ColumnSpec(name="Notes", data_type=DataType.TEXT, width=40),
                    ],
                    tab_color="F4B084",
                ),
                WorksheetSpec(
                    name="Opportunities",
                    purpose="Active sales opportunities",
                    columns=[
                        ColumnSpec(name="Opp ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Lead ID", data_type=DataType.TEXT, width=12),
                        ColumnSpec(name="Company", data_type=DataType.TEXT, width=30,
                                   formula='=VLOOKUP(B2, Leads!A:D, 4, FALSE)'),
                        ColumnSpec(name="Deal Value", data_type=DataType.CURRENCY, width=14),
                        ColumnSpec(name="Stage", data_type=DataType.DROPDOWN, width=20,
                                   validation={"type": "list", "options": ["Prospecting", "Qualification", "Proposal", "Negotiation", "Closed Won", "Closed Lost"]}),
                        ColumnSpec(name="Probability %", data_type=DataType.PERCENTAGE, width=14,
                                   formula='=SWITCH(E2, "Prospecting", 0.1, "Qualification", 0.25, "Proposal", 0.5, "Negotiation", 0.75, "Closed Won", 1, "Closed Lost", 0, 0)'),
                        ColumnSpec(name="Weighted Value", data_type=DataType.CURRENCY, width=16,
                                   formula='=D2*F2'),
                        ColumnSpec(name="Expected Close", data_type=DataType.DATE, width=14),
                        ColumnSpec(name="Owner", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Next Step", data_type=DataType.TEXT, width=40),
                    ],
                    tab_color="ED7D31",
                ),
                WorksheetSpec(
                    name="Activities",
                    purpose="Sales activities log",
                    columns=[
                        ColumnSpec(name="Date", data_type=DataType.DATE, width=12),
                        ColumnSpec(name="Opp ID", data_type=DataType.DROPDOWN, width=12),
                        ColumnSpec(name="Activity Type", data_type=DataType.DROPDOWN, width=18,
                                   validation={"type": "list", "options": ["Call", "Email", "Meeting", "Demo", "Proposal Sent", "Follow-up"]}),
                        ColumnSpec(name="Description", data_type=DataType.TEXT, width=50),
                        ColumnSpec(name="Outcome", data_type=DataType.DROPDOWN, width=15,
                                   validation={"type": "list", "options": ["Positive", "Neutral", "Negative", "No Response"]}),
                        ColumnSpec(name="Next Action", data_type=DataType.TEXT, width=40),
                    ],
                    tab_color="7030A0",
                ),
                WorksheetSpec(
                    name="Dashboard",
                    purpose="Sales performance overview",
                    columns=[
                        ColumnSpec(name="Metric", data_type=DataType.TEXT, width=25),
                        ColumnSpec(name="Value", data_type=DataType.TEXT, width=20),
                        ColumnSpec(name="Period", data_type=DataType.TEXT, width=15),
                    ],
                    kpis=[
                        {"name": "total_leads", "label": "Total Leads", "formula": '=COUNTA(Leads!A:A)-1', "format": "number"},
                        {"name": "qualified_leads", "label": "Qualified Leads", "formula": '=COUNTIF(Leads!H:H, "Qualified")', "format": "number"},
                        {"name": "conversion_rate", "label": "Conversion Rate", "formula": '=COUNTIF(Leads!H:H, "Converted")/MAX(1,COUNTA(Leads!A:A)-1)', "format": "percentage"},
                        {"name": "pipeline_value", "label": "Pipeline Value", "formula": '=SUMIF(Opportunities!E:E, "<>Closed Won", Opportunities!G:G)', "format": "currency"},
                        {"name": "won_value", "label": "Won Revenue", "formula": '=SUMIF(Opportunities!E:E, "Closed Won", Opportunities!D:D)', "format": "currency"},
                        {"name": "avg_deal_size", "label": "Avg Deal Size", "formula": '=AVERAGEIF(Opportunities!E:E, "Closed Won", Opportunities!D:D)', "format": "currency"},
                    ],
                    charts=[{
                        "type": "funnel",
                        "title": "Sales Funnel",
                        "data_range": "A1:B6",
                    }, {
                        "type": "line",
                        "title": "Pipeline Trend",
                        "data_range": "D1:E12",
                    }],
                    tab_color="C00000",
                ),
            ]
        )

        self.spec = spec
        self.history = [spec.model_dump()]
        return ValidationResult(is_valid=True, errors=[], warnings=[])


def create_specification_engine() -> 'SpecificationEngine':
    """Factory function to create a specification engine."""
    return SpecificationEngine()
