"""
AI Engine for AI Excel Product Studio.
Handles all Gemini API interactions with structured outputs and validation.
"""

import os
import json
import time
import logging
from typing import Optional, Dict, Any, List, Union
from dataclasses import dataclass
from pathlib import Path

try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False
    genai = None
    types = None

import streamlit as st

from config import get_config, SUPPORTED_GEMINI_MODELS
from utils.validators import validate_json_spec, WorkbookSpec, ValidationResult
from utils.security import validate_api_key


logger = logging.getLogger(__name__)


@dataclass
class AIResponse:
    """Structured response from AI operations."""
    success: bool
    data: Optional[Dict[str, Any]] = None
    error: Optional[str] = None
    raw_response: Optional[str] = None
    model_used: Optional[str] = None
    tokens_used: Optional[int] = None


class AIEngine:
    """Main AI engine for Gemini API interactions."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.client: Optional[genai.Client] = None
        self._initialize_client()

    def _initialize_client(self):
        """Initialize the Gemini client."""
        if not HAS_GENAI:
            logger.warning("google-genai not installed. AI features will be unavailable.")
            return

        api_key = self.config.gemini_api_key
        if not api_key:
            logger.info("No Gemini API key configured. AI features will be unavailable.")
            return

        if not validate_api_key(api_key):
            logger.warning("Invalid API key format")
            return

        try:
            self.client = genai.Client(api_key=api_key)
            logger.info(f"Gemini client initialized with model: {self.config.gemini_model}")
        except Exception as e:
            logger.error(f"Failed to initialize Gemini client: {e}")
            self.client = None

    def is_available(self) -> bool:
        """Check if AI engine is available."""
        return self.client is not None

    def test_connection(self) -> AIResponse:
        """Test the Gemini API connection."""
        if not self.is_available():
            return AIResponse(
                success=False,
                error="AI engine not initialized. Check API key configuration."
            )

        try:
            response = self.client.models.generate_content(
                model=self.config.gemini_model,
                contents="Say 'OK' if you can hear me.",
                config=types.GenerateContentConfig(
                    max_output_tokens=10,
                    temperature=0.0,
                )
            )
            return AIResponse(
                success=True,
                data={"response": response.text},
                model_used=self.config.gemini_model
            )
        except Exception as e:
            return AIResponse(
                success=False,
                error=f"Connection test failed: {str(e)}"
            )

    def _generate_with_retry(
        self,
        prompt: str,
        system_instruction: Optional[str] = None,
        response_schema: Optional[Dict] = None,
        temperature: float = 0.3,
        max_tokens: int = 8192,
    ) -> AIResponse:
        """Generate content with retry logic."""
        if not self.is_available():
            return AIResponse(
                success=False,
                error="AI engine not available"
            )

        last_error = None
        for attempt in range(self.config.gemini_max_retries):
            try:
                config_kwargs = {
                    "temperature": temperature,
                    "max_output_tokens": max_tokens,
                }

                if response_schema:
                    config_kwargs["response_mime_type"] = "application/json"
                    config_kwargs["response_schema"] = response_schema

                if system_instruction:
                    config_kwargs["system_instruction"] = system_instruction

                generate_config = types.GenerateContentConfig(**config_kwargs)

                response = self.client.models.generate_content(
                    model=self.config.gemini_model,
                    contents=prompt,
                    config=generate_config
                )

                return AIResponse(
                    success=True,
                    data=response.parsed if response.parsed else {"text": response.text},
                    raw_response=response.text,
                    model_used=self.config.gemini_model,
                    tokens_used=getattr(response.usage_metadata, 'total_token_count', None) if response.usage_metadata else None
                )

            except Exception as e:
                last_error = e
                logger.warning(f"Generation attempt {attempt + 1} failed: {e}")
                if attempt < self.config.gemini_max_retries - 1:
                    time.sleep(2 ** attempt)  # Exponential backoff

        return AIResponse(
            success=False,
            error=f"Generation failed after {self.config.gemini_max_retries} attempts: {str(last_error)}"
        )

    def generate_workbook_spec(
        self,
        product_name: str,
        product_description: str,
        detailed_prompt: str,
        target_audience: str = "",
        num_worksheets: int = 3,
        design_theme: str = "Modern Professional",
        currency: str = "USD",
        target_platform: str = "excel",
        sample_data_option: bool = True,
    ) -> AIResponse:
        """Generate a workbook specification from text prompt."""

        system_instruction = """You are an expert spreadsheet designer and financial modeler.
        Create detailed, professional Excel workbook specifications based on user requirements.
        Your output must be valid JSON matching the WorkbookSpec schema exactly.
        Include realistic formulas, proper data validation, conditional formatting, and charts.
        Make the workbook practical and immediately usable."""

        prompt = f"""Create a complete Excel workbook specification for the following product:

Product Name: {product_name}
Product Description: {product_description}
Detailed Requirements: {detailed_prompt}
Target Audience: {target_audience or "General users"}
Number of Worksheets: {num_worksheets}
Design Theme: {design_theme}
Currency: {currency}
Target Platform: {target_platform}
Include Sample Data: {sample_data_option}

Generate a detailed workbook specification with:
1. Workbook title and description
2. {num_worksheets} worksheets with clear purposes
3. For each worksheet:
   - Column definitions with data types
   - Realistic Excel formulas (SUM, IF, VLOOKUP, etc.)
   - Data validation rules (dropdowns, number ranges, dates)
   - Conditional formatting for status, alerts, highlights
   - Table definitions with proper naming
   - Chart specifications (type, data range, title)
   - KPI definitions for dashboards
   - Freeze panes, tab colors, navigation links
4. Design settings matching the theme
5. Sample data (10-20 rows per sheet with realistic values)
6. Clear user instructions

The specification must be production-ready with no placeholder formulas.
All formulas must reference actual columns and ranges.
Table names must be unique and valid Excel identifiers.
Chart data ranges must match actual worksheet data layout.

Output ONLY valid JSON matching the WorkbookSpec schema."""

        # Define JSON schema for structured output
        response_schema = {
            "type": "object",
            "properties": {
                "title": {"type": "string"},
                "description": {"type": "string"},
                "worksheets": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "name": {"type": "string"},
                            "purpose": {"type": "string"},
                            "columns": {
                                "type": "array",
                                "items": {
                                    "type": "object",
                                    "properties": {
                                        "name": {"type": "string"},
                                        "data_type": {"type": "string", "enum": ["text", "number", "currency", "percentage", "date", "datetime", "boolean", "dropdown", "formula"]},
                                        "description": {"type": "string"},
                                        "formula": {"type": "string"},
                                        "validation": {"type": "object"},
                                        "conditional_formatting": {"type": "array", "items": {"type": "object"}},
                                        "width": {"type": "number"},
                                        "format_string": {"type": "string"}
                                    },
                                    "required": ["name", "data_type"]
                                }
                            },
                            "tables": {"type": "array", "items": {"type": "object"}},
                            "charts": {"type": "array", "items": {"type": "object"}},
                            "kpis": {"type": "array", "items": {"type": "object"}},
                            "freeze_pane": {"type": "string"},
                            "tab_color": {"type": "string"},
                            "protection": {"type": "object"},
                            "navigation_links": {"type": "array", "items": {"type": "object"}}
                        },
                        "required": ["name", "purpose", "columns"]
                    }
                },
                "design_theme": {"type": "string"},
                "currency": {"type": "string"},
                "target_platform": {"type": "string", "enum": ["excel", "google_sheets"]},
                "sample_data_rows": {"type": "integer"},
                "user_instructions": {"type": "string"},
                "metadata": {"type": "object"}
            },
            "required": ["title", "worksheets", "design_theme", "currency", "target_platform"]
        }

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=response_schema,
            temperature=0.3,
            max_tokens=16384,
        )

    def analyze_reference_images(
        self,
        images: List[Any],
        additional_prompt: str = "",
        design_theme: str = "Modern Professional",
    ) -> AIResponse:
        """Analyze reference images to generate workbook specification."""

        if not self.is_available():
            return AIResponse(success=False, error="AI engine not available")

        if not images:
            return AIResponse(success=False, error="No images provided")

        system_instruction = """You are an expert at analyzing spreadsheet screenshots and dashboard images.
        Identify the structure, columns, formulas, charts, KPIs, and formatting from the images.
        Create a workbook specification that recreates the FUNCTIONALITY and VISUAL STYLE.
        Do NOT copy copyrighted branding, logos, or proprietary content.
        Focus on: worksheet layout, column headers, data types, formulas, charts, KPI cards, conditional formatting, tables.
        Be honest about what you can and cannot determine from images."""

        # Prepare image parts for the API
        image_parts = []
        for img in images:
            if hasattr(img, 'getvalue'):
                # BytesIO or similar
                image_data = img.getvalue()
            elif isinstance(img, bytes):
                image_data = img
            elif hasattr(img, 'read'):
                image_data = img.read()
            else:
                continue

            image_parts.append(types.Part.from_bytes(
                data=image_data,
                mime_type="image/png"  # Assume PNG, could detect from file
            ))

        prompt = f"""Analyze these spreadsheet/dashboard reference images and create a workbook specification.

Additional Requirements: {additional_prompt or "None"}
Design Theme: {design_theme}

For each image, identify:
1. Worksheet structure (columns, rows, headers)
2. Data types for each column
3. Visible formulas or calculated fields
4. Charts and their types/data ranges
5. KPI cards and metrics
6. Conditional formatting (colors, icons, data bars)
7. Tables and their structure
8. Color scheme and formatting style
9. Navigation or dashboard layout elements

Create a complete WorkbookSpec JSON that implements this functionality.
Include realistic sample data (10-15 rows).
Add proper formulas, validation, and formatting.
Note: You cannot see hidden formulas - infer reasonable ones from visible results."""

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=None,  # Images don't work well with strict schema
            temperature=0.3,
            max_tokens=16384,
        )

    def generate_editing_plan(
        self,
        current_workbook_info: Dict[str, Any],
        user_request: str,
    ) -> AIResponse:
        """Generate an editing plan for an existing workbook."""

        system_instruction = """You are an expert Excel developer. Analyze the current workbook structure
        and user's modification request. Create a detailed, step-by-step editing plan.
        The plan must be safe, preserve existing data, and be executable by an automated engine.
        Output a JSON editing plan with specific operations."""

        prompt = f"""Current Workbook Info:
{json.dumps(current_workbook_info, indent=2)}

User Request: {user_request}

Create an editing plan with these operations:
- add_worksheet: Add new worksheet with specification
- modify_worksheet: Modify existing worksheet (add columns, change formatting)
- add_formula: Add formulas to specific cells/ranges
- add_validation: Add data validation rules
- add_conditional_formatting: Add conditional formatting
- add_chart: Add new chart
- add_table: Convert range to table
- modify_chart: Modify existing chart
- set_tab_color: Change worksheet tab color
- freeze_panes: Set freeze panes
- add_protection: Protect sheets/cells
- add_navigation: Add hyperlinks between sheets

Each operation must specify:
- operation: operation type
- target: worksheet name or "workbook"
- details: specific parameters for the operation
- reason: why this operation is needed

Output ONLY valid JSON with an "operations" array."""

        response_schema = {
            "type": "object",
            "properties": {
                "operations": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "operation": {"type": "string"},
                            "target": {"type": "string"},
                            "details": {"type": "object"},
                            "reason": {"type": "string"}
                        },
                        "required": ["operation", "target", "details", "reason"]
                    }
                },
                "summary": {"type": "string"},
                "warnings": {"type": "array", "items": {"type": "string"}}
            },
            "required": ["operations", "summary"]
        }

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=response_schema,
            temperature=0.2,
            max_tokens=8192,
        )

    def generate_dashboard_recommendations(
        self,
        workbook_spec: Dict[str, Any],
        data_sample: Optional[Dict[str, Any]] = None,
    ) -> AIResponse:
        """Generate dashboard and chart recommendations for a workbook."""

        system_instruction = """You are a data visualization expert. Analyze the workbook structure
        and recommend optimal dashboards, charts, and KPIs.
        Provide specific, actionable recommendations with chart types, data ranges, and configurations."""

        prompt = f"""Workbook Specification:
{json.dumps(workbook_spec, indent=2)}

Data Sample: {json.dumps(data_sample, indent=2) if data_sample else "Not provided"}

Recommend:
1. Dashboard worksheets to add
2. KPI cards with formulas
3. Charts for each worksheet (type, data range, configuration)
4. Cross-sheet summary views
5. Conditional formatting for alerts
6. Navigation structure

Output JSON with recommendations array."""

        response_schema = {
            "type": "object",
            "properties": {
                "recommendations": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "type": {"type": "string", "enum": ["dashboard", "chart", "kpi", "conditional_format", "navigation"]},
                            "target_worksheet": {"type": "string"},
                            "title": {"type": "string"},
                            "description": {"type": "string"},
                            "config": {"type": "object"},
                            "priority": {"type": "integer"}
                        },
                        "required": ["type", "target_worksheet", "title", "config"]
                    }
                }
            },
            "required": ["recommendations"]
        }

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=response_schema,
            temperature=0.3,
            max_tokens=8192,
        )

    def generate_tutorial_script(
        self,
        workbook_spec: Dict[str, Any],
        video_duration: int = 120,
        style: str = "professional",
    ) -> AIResponse:
        """Generate a tutorial video script for the workbook."""

        system_instruction = """You are an instructional designer creating video tutorials for Excel products.
        Create a clear, engaging script that walks users through the workbook.
        Include timing, visual cues, and narration text."""

        prompt = f"""Workbook Specification:
{json.dumps(workbook_spec, indent=2)}

Video Duration: {video_duration} seconds
Style: {style}

Create a tutorial script with:
1. Introduction (10-15% of time)
2. Workbook overview (15-20%)
3. Worksheet-by-worksheet walkthrough (50-60%)
4. Data entry demonstration (10-15%)
5. Dashboard/formula explanation (10%)
6. Tips and troubleshooting (5-10%)
7. Conclusion (5%)

For each section, provide:
- Section title
- Duration in seconds
- Narration text
- Visual cues (what to show on screen)
- Highlight areas (specific cells/ranges to emphasize)
- Key points to cover

Output JSON with scenes array."""

        response_schema = {
            "type": "object",
            "properties": {
                "scenes": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "section": {"type": "string"},
                            "duration": {"type": "integer"},
                            "narration": {"type": "string"},
                            "visual_cues": {"type": "array", "items": {"type": "string"}},
                            "highlights": {"type": "array", "items": {"type": "string"}},
                            "key_points": {"type": "array", "items": {"type": "string"}}
                        },
                        "required": ["section", "duration", "narration"]
                    }
                },
                "total_duration": {"type": "integer"},
                "style": {"type": "string"}
            },
            "required": ["scenes", "total_duration"]
        }

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=response_schema,
            temperature=0.4,
            max_tokens=8192,
        )

    def generate_pdf_content(
        self,
        workbook_spec: Dict[str, Any],
    ) -> AIResponse:
        """Generate content for PDF user guide."""

        system_instruction = """You are a technical writer creating user guides for Excel products.
        Create comprehensive, well-structured documentation.
        Include practical examples and troubleshooting."""

        prompt = f"""Workbook Specification:
{json.dumps(workbook_spec, indent=2)}

Create a PDF user guide with these sections:
1. Product Title & Introduction
2. Getting Started (requirements, opening, enabling content)
3. Worksheet Guide (each worksheet purpose and layout)
4. Data Entry Instructions (what to enter where, validation rules)
5. Formula Reference (key formulas explained)
6. Dashboard Guide (how to read and use dashboards)
7. Customization Guide (changing themes, adding data, modifying formulas)
8. Troubleshooting (common issues and solutions)
9. Compatibility (Excel versions, Google Sheets, mobile)
10. Support Information

For each section, provide:
- Section title
- Content (markdown-formatted)
- Any screenshots needed (descriptions)
- Cross-references

Output JSON with sections array."""

        response_schema = {
            "type": "object",
            "properties": {
                "sections": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "title": {"type": "string"},
                            "content": {"type": "string"},
                            "screenshots": {"type": "array", "items": {"type": "string"}},
                            "cross_references": {"type": "array", "items": {"type": "string"}}
                        },
                        "required": ["title", "content"]
                    }
                },
                "appendices": {"type": "array", "items": {"type": "object"}}
            },
            "required": ["sections"]
        }

        return self._generate_with_retry(
            prompt=prompt,
            system_instruction=system_instruction,
            response_schema=response_schema,
            temperature=0.3,
            max_tokens=16384,
        )

    def parse_json_response(self, response: AIResponse) -> ValidationResult:
        """Parse and validate JSON from AI response."""
        if not response.success or not response.data:
            return ValidationResult(
                is_valid=False,
                errors=[response.error or "Unknown error"],
                warnings=[]
            )

        data = response.data
        if isinstance(data, dict) and "text" in data:
            # Raw text response, try to parse
            try:
                data = json.loads(data["text"])
            except json.JSONDecodeError:
                # Try to extract JSON from text
                text = data["text"]
                start = text.find("{")
                end = text.rfind("}") + 1
                if start >= 0 and end > start:
                    try:
                        data = json.loads(text[start:end])
                    except json.JSONDecodeError:
                        return ValidationResult(
                            is_valid=False,
                            errors=["Failed to parse JSON from AI response"],
                            warnings=[]
                        )
                else:
                    return ValidationResult(
                        is_valid=False,
                        errors=["No JSON found in AI response"],
                        warnings=[]
                    )

        return validate_json_spec(data)


def get_ai_engine() -> AIEngine:
    """Get or create AI engine instance (cached in session state)."""
    if "ai_engine" not in st.session_state:
        st.session_state.ai_engine = AIEngine()
    return st.session_state.ai_engine