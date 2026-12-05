"""
Helper utilities for AI Excel Product Studio.
Common functions for file handling, formatting, and data processing.
"""

import os
import json
import base64
import io
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Union, BinaryIO
from datetime import datetime
from dataclasses import asdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from PIL import Image


def format_currency(value: Union[int, float], currency: str = "USD") -> str:
    """Format a number as currency."""
    symbols = {
        "USD": "$",
        "EUR": "€",
        "GBP": "£",
        "JPY": "¥",
        "CAD": "C$",
        "AUD": "A$",
        "CHF": "CHF",
        "CNY": "¥",
    }
    symbol = symbols.get(currency.upper(), currency.upper() + " ")
    return f"{symbol}{value:,.2f}"


def format_percentage(value: Union[int, float], decimals: int = 1) -> str:
    """Format a number as percentage."""
    return f"{value * 100:.{decimals}f}%"


def format_number(value: Union[int, float], decimals: int = 2, use_commas: bool = True) -> str:
    """Format a number with optional comma separators."""
    if use_commas:
        return f"{value:,.{decimals}f}"
    return f"{value:.{decimals}f}"


def parse_currency_string(value: str, currency: str = "USD") -> Optional[float]:
    """Parse a currency string back to a number."""
    symbols = {"$", "€", "£", "¥", "C$", "A$", "CHF", "₹", "₩"}
    cleaned = value.strip()
    for sym in symbols:
        cleaned = cleaned.replace(sym, "")
    cleaned = cleaned.replace(",", "").replace(" ", "")
    try:
        return float(cleaned)
    except ValueError:
        return None


def excel_col_to_index(col: str) -> int:
    """Convert Excel column letter to 0-based index."""
    return column_index_from_string(col) - 1


def index_to_excel_col(index: int) -> str:
    """Convert 0-based index to Excel column letter."""
    return get_column_letter(index + 1)


def parse_cell_reference(ref: str) -> tuple:
    """Parse a cell reference like 'A1' into (row, col) 0-based indices."""
    col_str = ""
    row_str = ""
    for char in ref:
        if char.isalpha():
            col_str += char
        elif char.isdigit():
            row_str += char
    if not col_str or not row_str:
        raise ValueError(f"Invalid cell reference: {ref}")
    col = excel_col_to_index(col_str)
    row = int(row_str) - 1
    return (row, col)


def parse_range_reference(ref: str) -> tuple:
    """Parse a range reference like 'A1:B10' into ((start_row, start_col), (end_row, end_col))."""
    if ":" not in ref:
        cell = parse_cell_reference(ref)
        return (cell, cell)
    start_ref, end_ref = ref.split(":")
    return (parse_cell_reference(start_ref), parse_cell_reference(end_ref))


def rgb_to_hex(rgb: tuple) -> str:
    """Convert RGB tuple to hex color string."""
    return f"#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}"


def hex_to_rgb(hex_color: str) -> tuple:
    """Convert hex color string to RGB tuple."""
    hex_color = hex_color.lstrip("#")
    if len(hex_color) == 3:
        hex_color = "".join([c * 2 for c in hex_color])
    return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))


def adjust_color_brightness(hex_color: str, factor: float) -> str:
    """Adjust color brightness by factor (0.0 to 2.0)."""
    rgb = hex_to_rgb(hex_color)
    new_rgb = tuple(min(255, max(0, int(c * factor))) for c in rgb)
    return rgb_to_hex(new_rgb)


def generate_color_palette(base_color: str, count: int = 7) -> List[str]:
    """Generate a color palette from a base color."""
    base_rgb = hex_to_rgb(base_color)
    palette = []

    # Use HSL-like approach for harmonious colors
    import colorsys
    h, l, s = colorsys.rgb_to_hls(base_rgb[0]/255, base_rgb[1]/255, base_rgb[2]/255)

    for i in range(count):
        new_h = (h + i * 0.15) % 1.0
        new_l = max(0.2, min(0.8, l + (i % 3 - 1) * 0.1))
        new_s = max(0.3, min(0.9, s + (i % 2 - 0.5) * 0.1))
        r, g, b = colorsys.hls_to_rgb(new_h, new_l, new_s)
        palette.append(rgb_to_hex((int(r*255), int(g*255), int(b*255))))

    return palette


def image_to_base64(image: Image.Image, format: str = "PNG") -> str:
    """Convert PIL Image to base64 string."""
    buffer = io.BytesIO()
    image.save(buffer, format=format)
    return base64.b64encode(buffer.getvalue()).decode()


def base64_to_image(base64_str: str) -> Image.Image:
    """Convert base64 string to PIL Image."""
    image_data = base64.b64decode(base64_str)
    return Image.open(io.BytesIO(image_data))


def resize_image(image: Image.Image, max_size: tuple, maintain_aspect: bool = True) -> Image.Image:
    """Resize image to fit within max_size."""
    if maintain_aspect:
        image.thumbnail(max_size, Image.Resampling.LANCZOS)
    else:
        image = image.resize(max_size, Image.Resampling.LANCZOS)
    return image


def create_zip_archive(files: Dict[str, bytes], zip_name: str = "export.zip") -> bytes:
    """
    Create a ZIP archive from a dictionary of filename -> bytes.
    Returns the ZIP file as bytes.
    """
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for filename, content in files.items():
            zf.writestr(filename, content)
    buffer.seek(0)
    return buffer.read()


def extract_zip_archive(zip_bytes: bytes, extract_dir: Path) -> List[str]:
    """Extract a ZIP archive to a directory. Returns list of extracted filenames."""
    extracted = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
        zf.extractall(extract_dir)
        extracted = zf.namelist()
    return extracted


def dataframe_to_records(df: pd.DataFrame) -> List[Dict[str, Any]]:
    """Convert DataFrame to list of records, handling NaN and datetime."""
    records = df.to_dict(orient='records')
    for record in records:
        for key, value in record.items():
            if pd.isna(value):
                record[key] = None
            elif isinstance(value, (pd.Timestamp, datetime)):
                record[key] = value.isoformat()
    return records


def records_to_dataframe(records: List[Dict[str, Any]]) -> pd.DataFrame:
    """Convert list of records to DataFrame."""
    return pd.DataFrame(records)


def safe_json_dumps(obj: Any, **kwargs) -> str:
    """Safely serialize object to JSON, handling non-serializable types."""
    def default_serializer(o):
        if isinstance(o, (datetime, pd.Timestamp)):
            return o.isoformat()
        if isinstance(o, pd.DataFrame):
            return o.to_dict(orient='records')
        if isinstance(o, set):
            return list(o)
        if hasattr(o, '__dict__'):
            return o.__dict__
        return str(o)

    return json.dumps(obj, default=default_serializer, **kwargs)


def safe_json_loads(json_str: str) -> Any:
    """Safely parse JSON string."""
    try:
        return json.loads(json_str)
    except json.JSONDecodeError as e:
        raise ValueError(f"Invalid JSON: {e}")


def get_file_size_str(size_bytes: int) -> str:
    """Format file size in human-readable format."""
    for unit in ['B', 'KB', 'MB', 'GB']:
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"


def get_timestamp_str(format: str = "%Y%m%d_%H%M%S") -> str:
    """Get current timestamp as string."""
    return datetime.now().strftime(format)


def sanitize_dict_for_json(data: Dict[str, Any]) -> Dict[str, Any]:
    """Recursively sanitize a dictionary for JSON serialization."""
    result = {}
    for key, value in data.items():
        if isinstance(value, dict):
            result[key] = sanitize_dict_for_json(value)
        elif isinstance(value, list):
            result[key] = [sanitize_dict_for_json(v) if isinstance(v, dict) else v for v in value]
        elif isinstance(value, (datetime, pd.Timestamp)):
            result[key] = value.isoformat()
        elif pd.isna(value):
            result[key] = None
        elif hasattr(value, '__dict__'):
            result[key] = sanitize_dict_for_json(value.__dict__)
        else:
            result[key] = value
    return result


def merge_dicts(*dicts: Dict[str, Any]) -> Dict[str, Any]:
    """Merge multiple dictionaries, later ones override earlier."""
    result = {}
    for d in dicts:
        if d:
            result.update(d)
    return result


def chunk_list(lst: List[Any], chunk_size: int) -> List[List[Any]]:
    """Split a list into chunks of specified size."""
    return [lst[i:i + chunk_size] for i in range(0, len(lst), chunk_size)]


def flatten_dict(d: Dict[str, Any], parent_key: str = "", sep: str = ".") -> Dict[str, Any]:
    """Flatten a nested dictionary."""
    items = []
    for k, v in d.items():
        new_key = f"{parent_key}{sep}{k}" if parent_key else k
        if isinstance(v, dict):
            items.extend(flatten_dict(v, new_key, sep=sep).items())
        else:
            items.append((new_key, v))
    return dict(items)


def unflatten_dict(d: Dict[str, Any], sep: str = ".") -> Dict[str, Any]:
    """Unflatten a dictionary."""
    result = {}
    for key, value in d.items():
        parts = key.split(sep)
        current = result
        for part in parts[:-1]:
            if part not in current:
                current[part] = {}
            current = current[part]
        current[parts[-1]] = value
    return result


class ProgressTracker:
    """Track progress for long-running operations."""

    def __init__(self, total_steps: int, description: str = "Processing"):
        self.total_steps = total_steps
        self.current_step = 0
        self.description = description
        self.start_time = datetime.now()

    def update(self, step: int = 1, message: str = ""):
        self.current_step += step
        self.current_step = min(self.current_step, self.total_steps)

    def get_progress(self) -> float:
        return self.current_step / self.total_steps if self.total_steps > 0 else 1.0

    def get_eta(self) -> Optional[str]:
        if self.current_step == 0:
            return None
        elapsed = (datetime.now() - self.start_time).total_seconds()
        rate = self.current_step / elapsed
        remaining = (self.total_steps - self.current_step) / rate if rate > 0 else 0
        return f"{remaining:.0f}s"

    def is_complete(self) -> bool:
        return self.current_step >= self.total_steps


def apply_style_to_cell(ws, cell_ref: str, style: Dict[str, Any]):
    """Apply style dictionary to an openpyxl cell."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    cell = ws[cell_ref]

    if 'font' in style:
        font_data = style['font']
        cell.font = Font(
            name=font_data.get('name', 'Calibri'),
            size=font_data.get('size', 11),
            bold=font_data.get('bold', False),
            italic=font_data.get('italic', False),
            color=font_data.get('color', '000000'),
        )

    if 'fill' in style:
        fill_data = style['fill']
        cell.fill = PatternFill(
            start_color=fill_data.get('color', 'FFFFFF'),
            end_color=fill_data.get('color', 'FFFFFF'),
            fill_type=fill_data.get('type', 'solid'),
        )

    if 'alignment' in style:
        align_data = style['alignment']
        cell.alignment = Alignment(
            horizontal=align_data.get('horizontal', 'general'),
            vertical=align_data.get('vertical', 'bottom'),
            wrap_text=align_data.get('wrap_text', False),
        )

    if 'border' in style:
        border_data = style['border']
        side = Side(
            style=border_data.get('style', 'thin'),
            color=border_data.get('color', '000000'),
        )
        cell.border = Border(
            left=side if border_data.get('left', True) else None,
            right=side if border_data.get('right', True) else None,
            top=side if border_data.get('top', True) else None,
            bottom=side if border_data.get('bottom', True) else None,
        )

    if 'number_format' in style:
        cell.number_format = style['number_format']


def create_style_dict(
    font_name: str = "Calibri",
    font_size: int = 11,
    bold: bool = False,
    color: str = "000000",
    bg_color: str = None,
    alignment: str = "left",
    number_format: str = None,
    border: bool = True,
) -> Dict[str, Any]:
    """Create a style dictionary for apply_style_to_cell."""
    style = {
        'font': {
            'name': font_name,
            'size': font_size,
            'bold': bold,
            'color': color,
        },
        'alignment': {
            'horizontal': alignment,
            'vertical': 'center',
            'wrap_text': True,
        },
    }

    if bg_color:
        style['fill'] = {
            'color': bg_color,
            'type': 'solid',
        }

    if border:
        style['border'] = {
            'style': 'thin',
            'color': 'CCCCCC',
            'left': True,
            'right': True,
            'top': True,
            'bottom': True,
        }

    if number_format:
        style['number_format'] = number_format

    return style