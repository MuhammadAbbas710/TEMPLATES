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

    def add_worksheet(self, worksheet_spec: WorksheetSpec, position: int = -1) -> ValidationResult:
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

    def add_column(self, worksheet_name: str, column_spec: ColumnSpec) -> ValidationResult:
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
