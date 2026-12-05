"""
Security utilities for AI Excel Product Studio.
Handles file validation, sanitization, and secure operations.
"""

import os
import hashlib
import secrets
import tempfile
import shutil
from pathlib import Path
from typing import Optional, List, Tuple
import mimetypes

import streamlit as st

from config import get_config


class SecurityError(Exception):
    """Custom exception for security-related errors."""
    pass


class FileValidator:
    """Validates uploaded files for security and compatibility."""

    # Allowed MIME types for Excel files
    ALLOWED_EXCEL_MIMES = {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",  # .xlsx
        "application/vnd.ms-excel",  # .xls
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template",  # .xltx
    }

    # Allowed MIME types for images
    ALLOWED_IMAGE_MIMES = {
        "image/png",
        "image/jpeg",
        "image/webp",
    }

    # Allowed extensions
    ALLOWED_EXCEL_EXTS = {".xlsx", ".xls", ".xltx", ".xlsm"}
    ALLOWED_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}

    # Maximum file sizes (in bytes)
    MAX_EXCEL_SIZE = 50 * 1024 * 1024  # 50 MB
    MAX_IMAGE_SIZE = 20 * 1024 * 1024  # 20 MB

    def __init__(self, config=None):
        self.config = config or get_config()
        self.MAX_EXCEL_SIZE = self.config.max_upload_size_mb * 1024 * 1024

    def validate_excel_file(self, uploaded_file) -> Tuple[bool, str]:
        """
        Validate an uploaded Excel file.
        Returns (is_valid, error_message).
        """
        if uploaded_file is None:
            return False, "No file uploaded"

        # Check file size
        file_size = uploaded_file.size
        if file_size > self.MAX_EXCEL_SIZE:
            return False, f"File size ({file_size / 1024 / 1024:.1f} MB) exceeds maximum allowed ({self.config.max_upload_size_mb} MB)"

        if file_size == 0:
            return False, "File is empty"

        # Check file extension
        file_ext = Path(uploaded_file.name).suffix.lower()
        if file_ext not in self.ALLOWED_EXCEL_EXTS:
            return False, f"File extension '{file_ext}' not allowed. Allowed: {', '.join(self.ALLOWED_EXCEL_EXTS)}"

        # Check MIME type
        mime_type = uploaded_file.type or mimetypes.guess_type(uploaded_file.name)[0]
        if mime_type and mime_type not in self.ALLOWED_EXCEL_MIMES:
            return False, f"MIME type '{mime_type}' not allowed for Excel files"

        # Sanitize filename
        safe_name = self.sanitize_filename(uploaded_file.name)
        if safe_name != uploaded_file.name:
            # File name had suspicious characters
            pass  # We'll use the sanitized name

        return True, ""

    def validate_image_file(self, uploaded_file) -> Tuple[bool, str]:
        """
        Validate an uploaded image file.
        Returns (is_valid, error_message).
        """
        if uploaded_file is None:
            return False, "No file uploaded"

        # Check file size
        file_size = uploaded_file.size
        if file_size > self.MAX_IMAGE_SIZE:
            return False, f"Image size ({file_size / 1024 / 1024:.1f} MB) exceeds maximum allowed (20 MB)"

        if file_size == 0:
            return False, "Image file is empty"

        # Check file extension
        file_ext = Path(uploaded_file.name).suffix.lower()
        if file_ext not in self.ALLOWED_IMAGE_EXTS:
            return False, f"Image extension '{file_ext}' not allowed. Allowed: {', '.join(self.ALLOWED_IMAGE_EXTS)}"

        # Check MIME type
        mime_type = uploaded_file.type or mimetypes.guess_type(uploaded_file.name)[0]
        if mime_type and mime_type not in self.ALLOWED_IMAGE_MIMES:
            return False, f"MIME type '{mime_type}' not allowed for images"

        return True, ""

    def validate_multiple_images(self, uploaded_files: List) -> Tuple[bool, List[str]]:
        """
        Validate multiple uploaded image files.
        Returns (all_valid, error_messages).
        """
        if not uploaded_files:
            return False, ["No files uploaded"]

        if len(uploaded_files) > self.config.max_images_per_upload:
            return False, [f"Too many images ({len(uploaded_files)}). Maximum allowed: {self.config.max_images_per_upload}"]

        errors = []
        for i, file in enumerate(uploaded_files):
            valid, error = self.validate_image_file(file)
            if not valid:
                errors.append(f"Image {i+1} ({file.name}): {error}")

        return len(errors) == 0, errors

    @staticmethod
    def sanitize_filename(filename: str) -> str:
        """
        Sanitize a filename to prevent path traversal and other issues.
        """
        # Remove path components
        name = Path(filename).name

        # Remove any non-alphanumeric, dash, underscore, dot, or space
        # Keep only safe characters
        safe_chars = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_. ")
        name = "".join(c for c in name if c in safe_chars)

        # Limit length
        if len(name) > 255:
            name = name[:255]

        # Ensure it's not empty
        if not name or name.isspace():
            name = "unnamed_file"

        return name.strip()

    @staticmethod
    def generate_secure_filename(original_name: str, prefix: str = "") -> str:
        """
        Generate a secure random filename while preserving extension.
        """
        safe_original = FileValidator.sanitize_filename(original_name)
        ext = Path(safe_original).suffix
        random_part = secrets.token_urlsafe(16)
        if prefix:
            return f"{prefix}_{random_part}{ext}"
        return f"{random_part}{ext}"


class TempFileManager:
    """Manages temporary files with automatic cleanup."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.temp_dir = Path(self.config.temp_dir)
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self._created_files: List[Path] = []

    def create_temp_file(self, suffix: str = "", prefix: str = "tmp_") -> Path:
        """Create a temporary file and track it for cleanup."""
        fd, path = tempfile.mkstemp(suffix=suffix, prefix=prefix, dir=self.temp_dir)
        os.close(fd)
        temp_path = Path(path)
        self._created_files.append(temp_path)
        return temp_path

    def create_temp_dir(self, prefix: str = "tmp_") -> Path:
        """Create a temporary directory and track it for cleanup."""
        path = tempfile.mkdtemp(prefix=prefix, dir=self.temp_dir)
        temp_path = Path(path)
        self._created_files.append(temp_path)
        return temp_path

    def save_uploaded_file(self, uploaded_file, prefix: str = "") -> Path:
        """Save an uploaded file to a secure temporary location."""
        safe_name = FileValidator.generate_secure_filename(uploaded_file.name, prefix)
        temp_path = self.temp_dir / safe_name

        # Ensure unique name
        counter = 1
        while temp_path.exists():
            stem = temp_path.stem
            temp_path = self.temp_dir / f"{stem}_{counter}{temp_path.suffix}"
            counter += 1

        with open(temp_path, "wb") as f:
            f.write(uploaded_file.getbuffer())

        self._created_files.append(temp_path)
        return temp_path

    def cleanup(self):
        """Clean up all tracked temporary files."""
        for path in self._created_files:
            try:
                if path.is_file():
                    path.unlink()
                elif path.is_dir():
                    shutil.rmtree(path)
            except Exception:
                pass  # Best effort cleanup
        self._created_files.clear()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.cleanup()
        return False


class SessionFileManager:
    """Manages files within a Streamlit session."""

    def __init__(self):
        self.session_id = self._get_session_id()
        self.session_dir = Path("workspace") / "sessions" / self.session_id
        self.session_dir.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def _get_session_id() -> str:
        """Get or create a session ID."""
        if "session_file_id" not in st.session_state:
            st.session_state.session_file_id = secrets.token_urlsafe(16)
        return st.session_state.session_file_id

    def get_session_path(self) -> Path:
        """Get the session directory path."""
        return self.session_dir

    def save_file(self, file_data: bytes, filename: str) -> Path:
        """Save a file to the session directory."""
        safe_name = FileValidator.sanitize_filename(filename)
        file_path = self.session_dir / safe_name

        # Ensure unique name
        counter = 1
        while file_path.exists():
            stem = file_path.stem
            file_path = self.session_dir / f"{stem}_{counter}{file_path.suffix}"
            counter += 1

        with open(file_path, "wb") as f:
            f.write(file_data)

        return file_path

    def read_file(self, filename: str) -> Optional[bytes]:
        """Read a file from the session directory."""
        safe_name = FileValidator.sanitize_filename(filename)
        file_path = self.session_dir / safe_name
        if file_path.exists():
            with open(file_path, "rb") as f:
                return f.read()
        return None

    def list_files(self) -> List[Path]:
        """List all files in the session directory."""
        return list(self.session_dir.iterdir()) if self.session_dir.exists() else []

    def delete_file(self, filename: str) -> bool:
        """Delete a file from the session directory."""
        safe_name = FileValidator.sanitize_filename(filename)
        file_path = self.session_dir / safe_name
        if file_path.exists():
            file_path.unlink()
            return True
        return False

    def cleanup_session(self):
        """Clean up the entire session directory."""
        if self.session_dir.exists():
            shutil.rmtree(self.session_dir)


def validate_api_key(api_key: str) -> bool:
    """
    Validate API key format (basic validation).
    """
    if not api_key:
        return False
    # Google AI Studio API keys typically start with "AIza" or similar
    # Basic length and character check
    if len(api_key) < 20:
        return False
    # Allow alphanumeric, dash, underscore
    allowed = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_")
    return all(c in allowed for c in api_key)


def hash_file_content(content: bytes) -> str:
    """Generate SHA256 hash of file content."""
    return hashlib.sha256(content).hexdigest()[:16]


def safe_join(base: Path, *paths: str) -> Path:
    """
    Safely join paths, preventing directory traversal.
    """
    base = base.resolve()
    target = (base / Path(*paths)).resolve()
    if not target.is_relative_to(base):
        raise SecurityError("Path traversal attempt detected")
    return target