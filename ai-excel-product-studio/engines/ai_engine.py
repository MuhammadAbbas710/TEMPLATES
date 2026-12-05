"""
AI Engine for AI Excel Product Studio - Fixed for Streamlit Cloud
"""

import os
import json
import time
import logging
from typing import Optional, Dict, Any, List, Union
from dataclasses import dataclass
from pathlib import Path

# Handle google-genai gracefully
try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False
    genai = None
    types = None

import streamlit as st

# Graceful imports for local modules
def get_config():
    class Config:
        gemini_api_key = os.environ.get("GEMINI_API_KEY")
        gemini_model = os.environ.get("GEMINI_MODEL", "gemini-2.0-flash-exp")
        gemini_timeout = 60
        gemini_max_retries = 3
    return Config()

SUPPORTED_GEMINI_MODELS = ["gemini-2.0-flash-exp", "gemini-1.5-pro", "gemini-1.5-flash"]

def validate_api_key(key: str) -> bool:
    return bool(key and len(key) > 10)

class ValidationResult:
    def __init__(self, is_valid=True, errors=None, warnings=None):
        self.is_valid = is_valid
        self.errors = errors or []
        self.warnings = warnings or []

def validate_json_spec(data):
    return ValidationResult(is_valid=True)

class WorkbookSpec:
    pass

logger = logging.getLogger(__name__)


@dataclass
class AIResponse:
    success: bool
    data: Optional[Dict[str, Any]] = None
    error: Optional[str] = None
    raw_response: Optional[str] = None
    model_used: Optional[str] = None
    tokens_used: Optional[int] = None


class AIEngine:
    def __init__(self, config=None):
        self.config = config or get_config()
        self.client = None
        self._initialize_client()

    def _initialize_client(self):
        if not HAS_GENAI:
            logger.warning("google-genai not installed")
            return
        api_key = self.config.gemini_api_key
        if not api_key or not validate_api_key(api_key):
            logger.info("No valid Gemini API key")
            return
        try:
            self.client = genai.Client(api_key=api_key)
            logger.info(f"Gemini client initialized: {self.config.gemini_model}")
        except Exception as e:
            logger.error(f"Failed to initialize Gemini client: {e}")
            self.client = None

    def is_available(self) -> bool:
        return self.client is not None

    def test_connection(self) -> 'AIResponse':
        if not self.is_available():
            return AIResponse(success=False, error="AI engine not initialized")
        try:
            if HAS_GENAI and types:
                config = types.GenerateContentConfig(max_output_tokens=10, temperature=0.0)
            else:
                config = {"max_output_tokens": 10, "temperature": 0.0}
            response = self.client.models.generate_content(model=self.config.gemini_model, contents="Say 'OK'", config=config)
            return AIResponse(success=True, data={"response": response.text}, model_used=self.config.gemini_model)
        except Exception as e:
            return AIResponse(success=False, error=f"Connection failed: {e}")

    def _generate_with_retry(self, prompt: str, system_instruction: str = None, response_schema: dict = None, temperature: float = 0.3, max_tokens: int = 8192) -> 'AIResponse':
        if not self.is_available():
            return AIResponse(success=False, error="AI engine not available")
        last_error = None
        for attempt in range(self.config.gemini_max_retries):
            try:
                config_kwargs = {"temperature": temperature, "max_output_tokens": max_tokens}
                if response_schema:
                    config_kwargs["response_mime_type"] = "application/json"
                    config_kwargs["response_schema"] = response_schema
                if system_instruction:
                    config_kwargs["system_instruction"] = system_instruction
                
                if HAS_GENAI and types:
                    generate_config = types.GenerateContentConfig(**config_kwargs)
                else:
                    generate_config = config_kwargs
                
                response = self.client.models.generate_content(model=self.config.gemini_model, contents=prompt, config=generate_config)
                return AIResponse(success=True, data=response.parsed or {"text": response.text}, raw_response=response.text, model_used=self.config.gemini_model, tokens_used=getattr(response.usage_metadata, 'total_token_count', None) if response.usage_metadata else None)
            except Exception as e:
                last_error = e
                logger.warning(f"Attempt {attempt + 1} failed: {e}")
                if attempt < self.config.gemini_max_retries - 1:
                    time.sleep(2 ** attempt)
        return AIResponse(success=False, error=f"Failed after {self.config.gemini_max_retries} attempts: {last_error}")

    def generate_workbook_spec(self, product_name: str, product_description: str, detailed_prompt: str, target_audience: str = "", num_worksheets: int = 3, design_theme: str = "Modern Professional", currency: str = "USD", target_platform: str = "excel", sample_data_option: bool = True) -> 'AIResponse':
        system_instruction = "You are an expert spreadsheet designer. Create detailed Excel workbook specifications as valid JSON."
        prompt = f"""Create a complete Excel workbook specification for:
Product Name: {product_name}
Description: {product_description}
Requirements: {detailed_prompt}
Target Audience: {target_audience}
Worksheets: {num_worksheets}
Theme: {design_theme}
Currency: {currency}
Platform: {target_platform}
Sample Data: {sample_data_option}

Output valid JSON WorkbookSpec with worksheets, columns, formulas, charts, validation, tables, KPIs."""
        response_schema = {"type": "object", "properties": {"title": {"type": "string"}, "description": {"type": "string"}, "worksheets": {"type": "array", "items": {"type": "object", "properties": {"name": {"type": "string"}, "purpose": {"type": "string"}, "columns": {"type": "array", "items": {"type": "object", "properties": {"name": {"type": "string"}, "data_type": {"type": "string"}, "description": {"type": "string"}, "formula": {"type": "string"}, "validation": {"type": "object"}, "conditional_formatting": {"type": "array"}, "width": {"type": "number"}, "format_string": {"type": "string"}}, "required": ["name", "data_type"]}}, "tables": {"type": "array"}, "charts": {"type": "array"}, "kpis": {"type": "array"}, "freeze_pane": {"type": "string"}, "tab_color": {"type": "string"}, "protection": {"type": "object"}, "navigation_links": {"type": "array"}}, "required": ["name", "purpose", "columns"]}}, "design_theme": {"type": "string"}, "currency": {"type": "string"}, "target_platform": {"type": "string"}, "sample_data_rows": {"type": "integer"}, "user_instructions": {"type": "string"}, "metadata": {"type": "object"}}, "required": ["title", "worksheets", "design_theme", "currency", "target_platform"]}
        return self._generate_with_retry(prompt, system_instruction, response_schema, temperature=0.3, max_tokens=16384)

    def analyze_reference_images(self, images: List[Any], additional_prompt: str = "", design_theme: str = "Modern Professional") -> 'AIResponse':
        if not self.is_available() or not images:
            return AIResponse(success=False, error="AI not available or no images")
        image_parts = []
        for img in images:
            data = img.getvalue() if hasattr(img, 'getvalue') else (img.read() if hasattr(img, 'read') else img)
            if isinstance(data, bytes):
                image_parts.append(types.Part.from_bytes(data=data, mime_type="image/png"))
        prompt = f"Analyze these spreadsheet images and create a workbook spec. Theme: {design_theme}. Additional: {additional_prompt}"
        system_instruction = "Analyze spreadsheet screenshots. Identify structure, columns, formulas, charts, KPIs. Recreate functionality, not branding."
        return self._generate_with_retry(prompt, system_instruction, temperature=0.3, max_tokens=16384)

    def generate_editing_plan(self, current_workbook_info: Dict[str, Any], user_request: str) -> 'AIResponse':
        system_instruction = "You are an Excel expert. Create a safe editing plan as JSON."
        prompt = f"Workbook: {json.dumps(current_workbook_info, indent=2)}\nRequest: {user_request}\nOutput JSON with operations array."
        response_schema = {"type": "object", "properties": {"operations": {"type": "array", "items": {"type": "object", "properties": {"operation": {"type": "string"}, "target": {"type": "string"}, "details": {"type": "object"}, "reason": {"type": "string"}}, "required": ["operation", "target", "details", "reason"]}}, "summary": {"type": "string"}, "warnings": {"type": "array"}}, "required": ["operations", "summary"]}
        return self._generate_with_retry(prompt, system_instruction, response_schema, temperature=0.2)

    def generate_dashboard_recommendations(self, workbook_spec: Dict[str, Any], data_sample: Dict = None) -> 'AIResponse':
        system_instruction = "You are a data viz expert. Recommend dashboards, charts, KPIs as JSON."
        prompt = f"Spec: {json.dumps(workbook_spec)}\nData: {json.dumps(data_sample or {})}\nRecommend charts, KPIs, dashboards."
        response_schema = {"type": "object", "properties": {"recommendations": {"type": "array", "items": {"type": "object", "properties": {"type": {"type": "string"}, "target_worksheet": {"type": "string"}, "title": {"type": "string"}, "description": {"type": "string"}, "config": {"type": "object"}, "priority": {"type": "integer"}}, "required": ["type", "target_worksheet", "title", "config"]}}}, "required": ["recommendations"]}
        return self._generate_with_retry(prompt, system_instruction, response_schema, temperature=0.3)

    def generate_tutorial_script(self, workbook_spec: Dict[str, Any], video_duration: int = 120, style: str = "professional") -> 'AIResponse':
        system_instruction = "Create a tutorial video script as JSON with scenes."
        prompt = f"Workbook: {json.dumps(workbook_spec)}\nDuration: {video_duration}s\nStyle: {style}\nCreate scenes: intro, overview, worksheets, demo, tips, conclusion."
        response_schema = {"type": "object", "properties": {"scenes": {"type": "array", "items": {"type": "object", "properties": {"section": {"type": "string"}, "duration": {"type": "integer"}, "narration": {"type": "string"}, "visual_cues": {"type": "array"}, "highlights": {"type": "array"}, "key_points": {"type": "array"}}, "required": ["section", "duration", "narration"]}}, "total_duration": {"type": "integer"}}, "required": ["scenes", "total_duration"]}
        return self._generate_with_retry(prompt, system_instruction, response_schema, temperature=0.4)

    def generate_pdf_content(self, workbook_spec: Dict[str, Any]) -> 'AIResponse':
        system_instruction = "Create PDF user guide content as JSON."
        prompt = f"Workbook: {json.dumps(workbook_spec)}\nCreate sections: intro, getting started, worksheets, data entry, formulas, dashboard, customization, troubleshooting, compatibility."
        response_schema = {"type": "object", "properties": {"sections": {"type": "array", "items": {"type": "object", "properties": {"title": {"type": "string"}, "content": {"type": "string"}, "screenshots": {"type": "array"}, "cross_references": {"type": "array"}}, "required": ["title", "content"]}}}, "required": ["sections"]}
        return self._generate_with_retry(prompt, system_instruction, response_schema, temperature=0.3)

    def parse_json_response(self, response: 'AIResponse') -> ValidationResult:
        if not response.success or not response.data:
            return ValidationResult(is_valid=False, errors=[response.error or "Unknown"], warnings=[])
        data = response.data
        if isinstance(data, dict) and "text" in data:
            try:
                data = json.loads(data["text"])
            except:
                return ValidationResult(is_valid=False, errors=["Failed to parse JSON"], warnings=[])
        return validate_json_spec(data)


def get_ai_engine() -> 'AIEngine':
    if "ai_engine" not in st.session_state:
        st.session_state.ai_engine = AIEngine()
    return st.session_state.ai_engine


# Required imports (moved to top in actual file - keeping here for reference)
# import json
# import time
# from typing import Optional, Dict, Any, List, Union
# from dataclasses import dataclass
# from pathlib import Path
#
# try:
#     from google import genai
#     from google.genai import types
#     HAS_GENAI = True
# except ImportError:
#     HAS_GENAI = False
#     genai = None
#     types = None
