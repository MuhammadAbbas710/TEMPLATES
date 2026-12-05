"""
Export Engine for AI Excel Product Studio.
Packages all generated files into a complete digital product ZIP.
"""

import io
import os
import zipfile
import json
from typing import Dict, List, Any, Optional, BinaryIO
from pathlib import Path
from dataclasses import dataclass, asdict
from datetime import datetime

from config import get_config
from utils.helpers import create_zip_archive, get_file_size_str


@dataclass
class ExportFile:
    """Represents a file in the export package."""
    path: str
    content: bytes
    description: str
    size: int = 0

    def __post_init__(self):
        self.size = len(self.content) if self.content else 0


@dataclass
class ExportManifest:
    """Manifest of the export package."""
    product_name: str
    created_at: str
    version: str
    files: List[Dict[str, Any]]
    total_size: int
    file_count: int


class ExportEngine:
    """Engine for creating complete digital product packages."""

    def __init__(self, config=None):
        self.config = config or get_config()
        self.export_name = self.config.export_zip_name

    def create_product_package(
        self,
        workbook_bytes: bytes,
        workbook_spec: Dict[str, Any],
        pdf_guide_bytes: bytes = None,
        setup_instructions_bytes: bytes = None,
        listing_images: Dict[str, str] = None,
        video_bytes: bytes = None,
        video_script: str = None,
        thumbnail_bytes: bytes = None,
    ) -> Dict[str, Any]:
        """
        Create a complete digital product ZIP package.
        Returns dict with zip_bytes, manifest, and file list.
        """
        files = []

        # 1. Main Excel Workbook
        product_title = workbook_spec.get('title', 'AI_Excel_Product')
        safe_title = self._sanitize_filename(product_title)

        files.append(ExportFile(
            path=f"{safe_title}.xlsx",
            content=workbook_bytes,
            description="Main Excel workbook"
        ))

        # 2. PDF Guides
        if pdf_guide_bytes:
            files.append(ExportFile(
                path="PDF_Guide/User_Guide.pdf",
                content=pdf_guide_bytes,
                description="Complete user guide with instructions"
            ))

        if setup_instructions_bytes:
            files.append(ExportFile(
                path="PDF_Guide/Setup_Instructions.pdf",
                content=setup_instructions_bytes,
                description="Quick setup guide"
            ))

        # 3. Etsy Listing Images
        if listing_images:
            for name, base64_img in listing_images.items():
                # Convert base64 to bytes
                import base64
                img_bytes = base64.b64decode(base64_img)
                files.append(ExportFile(
                    path=f"Etsy_Listing_Images/{name}.png",
                    content=img_bytes,
                    description=f"Etsy listing image: {name}"
                ))

        # 4. Thumbnail
        if thumbnail_bytes:
            files.append(ExportFile(
                path="Etsy_Listing_Images/Main_Thumbnail.png",
                content=thumbnail_bytes,
                description="Main product thumbnail"
            ))

        # 5. Tutorial Video
        if video_bytes:
            files.append(ExportFile(
                path="Tutorial/Instructional_Video.mp4",
                content=video_bytes,
                description="Instructional video tutorial"
            ))

        # 6. Tutorial Script
        if video_script:
            files.append(ExportFile(
                path="Tutorial/Tutorial_Script.pdf",
                content=video_script.encode('utf-8'),
                description="Video tutorial script"
            ))

        # 7. Documentation
        readme_content = self._generate_readme(workbook_spec)
        files.append(ExportFile(
            path="Documentation/README.txt",
            content=readme_content.encode('utf-8'),
            description="Product documentation"
        ))

        # Create manifest
        manifest = ExportManifest(
            product_name=product_title,
            created_at=datetime.now().isoformat(),
            version="1.0.0",
            files=[{
                "path": f.path,
                "description": f.description,
                "size": f.size,
                "size_str": get_file_size_str(f.size)
            } for f in files],
            total_size=sum(f.size for f in files),
            file_count=len(files)
        )

        # Add manifest to files
        manifest_json = json.dumps(asdict(manifest), indent=2)
        files.append(ExportFile(
            path="Documentation/manifest.json",
            content=manifest_json.encode('utf-8'),
            description="Package manifest"
        ))

        # Create ZIP
        zip_dict = {f.path: f.content for f in files}
        zip_bytes = create_zip_archive(zip_dict, f"{safe_title}_Package.zip")

        return {
            "success": True,
            "zip_bytes": zip_bytes,
            "manifest": asdict(manifest),
            "files": [{
                "path": f.path,
                "description": f.description,
                "size": f.size,
                "size_str": get_file_size_str(f.size)
            } for f in files]
        }

    def create_individual_downloads(self, package_result: Dict[str, Any]) -> Dict[str, bytes]:
        """Extract individual files from package for separate downloads."""
        zip_bytes = package_result.get("zip_bytes", b"")
        if not zip_bytes:
            return {}

        downloads = {}
        with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
            for name in zf.namelist():
                downloads[name] = zf.read(name)

        return downloads

    def validate_package(self, zip_bytes: bytes) -> Dict[str, Any]:
        """Validate a package ZIP file."""
        result = {
            "valid": True,
            "errors": [],
            "warnings": [],
            "files": [],
            "total_size": 0,
            "has_workbook": False,
            "has_pdf": False,
            "has_images": False,
            "has_video": False,
        }

        try:
            with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
                for name in zf.namelist():
                    info = zf.getinfo(name)
                    result["files"].append({
                        "name": name,
                        "size": info.file_size,
                        "size_str": get_file_size_str(info.file_size)
                    })
                    result["total_size"] += info.file_size

                    # Check for required files
                    if name.endswith('.xlsx') and not name.startswith('.'):
                        result["has_workbook"] = True
                    if name.endswith('.pdf'):
                        result["has_pdf"] = True
                    if name.lower().endswith(('.png', '.jpg', '.jpeg')):
                        result["has_images"] = True
                    if name.lower().endswith('.mp4'):
                        result["has_video"] = True

                # Validate structure
                if not result["has_workbook"]:
                    result["errors"].append("Missing Excel workbook (.xlsx)")
                    result["valid"] = False

                if not result["has_pdf"]:
                    result["warnings"].append("No PDF guide included")

                if not result["has_images"]:
                    result["warnings"].append("No listing images included")

        except zipfile.BadZipFile:
            result["valid"] = False
            result["errors"].append("Invalid ZIP file")

        except Exception as e:
            result["valid"] = False
            result["errors"].append(f"Validation error: {str(e)}")

        return result

    def _sanitize_filename(self, filename: str) -> str:
        """Sanitize filename for safe use in ZIP."""
        # Remove invalid characters
        invalid = '<>:"/\\|?*'
        for char in invalid:
            filename = filename.replace(char, '_')

        # Limit length
        if len(filename) > 100:
            filename = filename[:100]

        return filename.strip()

    def _generate_readme(self, spec: Dict[str, Any]) -> str:
        """Generate README.txt content."""
        lines = [
            f"{'=' * 60}",
            f"{spec.get('title', 'AI Excel Product')}",
            f"{'=' * 60}",
            "",
            f"Description: {spec.get('description', 'Professional Excel workbook')}",
            f"Version: 1.0.0",
            f"Created: {datetime.now().strftime('%Y-%m-%d')}",
            f"Theme: {spec.get('design_theme', 'Modern Professional')}",
            f"Currency: {spec.get('currency', 'USD')}",
            f"Target Platform: {spec.get('target_platform', 'excel').title()}",
            "",
            f"{'=' * 60}",
            "PACKAGE CONTENTS",
            f"{'=' * 60}",
            "",
            "📁 Excel_Workbook.xlsx          - Main workbook file",
            "📁 PDF_Guide/                   - Documentation folder",
            "   ├── User_Guide.pdf           - Complete user manual",
            "   └── Setup_Instructions.pdf   - Quick start guide",
            "📁 Etsy_Listing_Images/         - Marketing images",
            "   ├── Main_Thumbnail.png       - Main product image",
            "   ├── Dashboard_Preview.png    - Dashboard screenshot",
            "   ├── Features_Benefits.png    - Features overview",
            "   ├── Worksheets_Preview.png   - Worksheet previews",
            "   ├── Whats_Included.png       - Package contents",
            "   ├── Compatibility.png        - Platform compatibility",
            "   ├── How_It_Works.png         - Usage steps",
            "   └── Product_Mockup.png       - Product in use",
            "📁 Tutorial/                    - Video tutorial",
            "   ├── Instructional_Video.mp4  - Video walkthrough",
            "   └── Tutorial_Script.pdf      - Video script",
            "📁 Documentation/               - Additional docs",
            "   ├── README.txt               - This file",
            "   └── manifest.json            - Package manifest",
            "",
            f"{'=' * 60}",
            "WORKSHEETS INCLUDED",
            f"{'=' * 60}",
        ]

        for ws in spec.get('worksheets', []):
            ws_name = ws.get('name', 'Sheet')
            ws_purpose = ws.get('purpose', 'General purpose')
            col_count = len(ws.get('columns', []))
            chart_count = len(ws.get('charts', []))
            lines.append(f"  • {ws_name} — {ws_purpose} ({col_count} columns, {chart_count} charts)")

        lines.extend([
            "",
            f"{'=' * 60}",
            "GETTING STARTED",
            f"{'=' * 60}",
            "",
            "1. Open Excel_Workbook.xlsx in Microsoft Excel, Google Sheets,",
            "   LibreOffice Calc, or compatible spreadsheet application.",
            "",
            "2. If prompted, click 'Enable Content' or 'Enable Editing' to",
            "   activate formulas and automatic calculations.",
            "",
            "3. Start with the first worksheet (usually Dashboard or Instructions).",
            "",
            "4. Enter your data in the input sheets. Formulas, charts, and",
            "   dashboards will update automatically.",
            "",
            "5. Refer to PDF_Guide/User_Guide.pdf for detailed instructions.",
            "",
            f"{'=' * 60}",
            "SUPPORT",
            f"{'=' * 60}",
            "",
            "For questions or support, please refer to the product listing",
            "or contact the seller through the marketplace platform.",
            "",
            f"Generated by AI Excel Product Studio",
            f"https://github.com/your-repo/ai-excel-product-studio",
        ])

        return "\n".join(lines)

    def extract_package(self, zip_bytes: bytes, extract_dir: Path) -> List[str]:
        """Extract a package ZIP to a directory."""
        extract_dir.mkdir(parents=True, exist_ok=True)

        extracted = []
        with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
            zf.extractall(extract_dir)
            extracted = zf.namelist()

        return extracted


def create_export_engine(config=None) -> ExportEngine:
    """Factory function to create an export engine."""
    return ExportEngine(config)