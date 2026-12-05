"""
Tests for export engine functionality.
"""

import pytest
import io
import zipfile

from engines import (
    create_export_engine, ExportEngine,
    create_excel_engine, ExcelEngine,
    create_specification_engine, SpecificationEngine
)
from utils.validators import WorkbookSpec, WorksheetSpec, ColumnSpec, DataType


class TestExportEngine:
    """Test export engine functionality."""

    def setup_method(self):
        self.export_engine = create_export_engine()
        self.excel_engine = create_excel_engine()
        self.spec_engine = create_specification_engine()

    def create_sample_workbook(self) -> bytes:
        """Create a sample workbook for testing."""
        self.spec_engine.create_sample_spec("basic")
        spec = self.spec_engine.get_spec()

        result = self.excel_engine.generate_workbook(spec)
        return self.excel_engine.get_workbook_bytes()

    def test_create_product_package(self):
        """Test creating a complete product package."""
        workbook_bytes = self.create_sample_workbook()
        spec = self.spec_engine.get_spec()

        # Create sample PDF
        pdf_bytes = b"%PDF-1.4\n%Test PDF content"

        # Create sample image
        import base64
        from PIL import Image
        img = Image.new('RGB', (100, 100), color='red')
        img_buffer = io.BytesIO()
        img.save(img_buffer, format='PNG')
        img_b64 = base64.b64encode(img_buffer.getvalue()).decode()

        result = self.export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=spec.model_dump(),
            pdf_guide_bytes=pdf_bytes,
            setup_instructions_bytes=pdf_bytes,
            listing_images={"Main_Thumbnail": img_b64, "Dashboard_Preview": img_b64},
            video_bytes=b"fake video content",
            video_script="Test script content",
        )

        assert result["success"]
        assert "zip_bytes" in result
        assert "manifest" in result
        assert "files" in result

        # Verify ZIP is valid
        zip_bytes = result["zip_bytes"]
        assert len(zip_bytes) > 0

        with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
            file_list = zf.namelist()
            assert any(f.endswith('.xlsx') for f in file_list)
            assert any(f.endswith('.pdf') for f in file_list)
            assert any(f.endswith('.png') for f in file_list)
            assert 'Documentation/README.txt' in file_list
            assert 'Documentation/manifest.json' in file_list

    def test_package_manifest(self):
        """Test package manifest structure."""
        workbook_bytes = self.create_sample_workbook()
        spec = self.spec_engine.get_spec()

        result = self.export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=spec.model_dump(),
        )

        manifest = result["manifest"]
        assert "product_name" in manifest
        assert "created_at" in manifest
        assert "version" in manifest
        assert "files" in manifest
        assert "total_size" in manifest
        assert "file_count" in manifest

        assert manifest["file_count"] > 0
        assert manifest["total_size"] > 0

        for file_info in manifest["files"]:
            assert "path" in file_info
            assert "description" in file_info
            assert "size" in file_info
            assert "size_str" in file_info

    def test_validate_package(self):
        """Test package validation."""
        workbook_bytes = self.create_sample_workbook()
        spec = self.spec_engine.get_spec()

        result = self.export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=spec.model_dump(),
        )

        validation = self.export_engine.validate_package(result["zip_bytes"])
        assert validation["valid"]
        assert validation["has_workbook"]
        assert validation["has_pdf"]  # Setup instructions are included by default

    def test_validate_invalid_package(self):
        """Test validation of invalid package."""
        # Corrupted ZIP
        validation = self.export_engine.validate_package(b"not a zip file")
        assert not validation["valid"]
        assert len(validation["errors"]) > 0

    def test_individual_downloads(self):
        """Test extracting individual files from package."""
        workbook_bytes = self.create_sample_workbook()
        spec = self.spec_engine.get_spec()

        result = self.export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=spec.model_dump(),
        )

        downloads = self.export_engine.create_individual_downloads(result)
        assert len(downloads) > 0

        # Check key files are present
        file_names = list(downloads.keys())
        assert any(f.endswith('.xlsx') for f in file_names)
        assert any('README' in f for f in file_names)

    def test_extract_package(self):
        """Test extracting package to directory."""
        import tempfile
        workbook_bytes = self.create_sample_workbook()
        spec = self.spec_engine.get_spec()

        result = self.export_engine.create_product_package(
            workbook_bytes=workbook_bytes,
            workbook_spec=spec.model_dump(),
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            from pathlib import Path
            extract_dir = Path(tmpdir) / "extracted"
            extracted = self.export_engine.extract_package(result["zip_bytes"], extract_dir)

            assert len(extracted) > 0
            assert extract_dir.exists()
            assert (extract_dir / "Documentation" / "README.txt").exists()


if __name__ == "__main__":
    pytest.main([__file__, "-v"])