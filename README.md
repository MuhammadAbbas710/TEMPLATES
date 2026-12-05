# TEMPLATES# AI Excel Product Studio

A professional AI-powered platform for creating Excel digital products. Transform your ideas into complete, sellable Excel workbooks with automated formulas, charts, dashboards, marketing materials, and instructional content.

## Features

### 🎯 Core Workbook Creation
- **AI Spreadsheet Creator**: Generate complete workbooks from natural language prompts
- **Reference Image Builder**: Analyze spreadsheet screenshots and recreate functionality
- **Upload & Improve**: Enhance existing Excel files with AI-powered suggestions
- **AI Workbook Editor**: Chat-based editing for modifications

### 📊 Visualization & Dashboards
- **Dashboard & Chart Studio**: Create interactive dashboards with KPIs and charts
- **Multiple Chart Types**: Column, bar, line, pie, doughnut, area, scatter, radar
- **KPI Designer**: Build key performance indicators with formulas

### 🎨 Marketing Materials
- **Etsy Thumbnail Studio**: Generate professional listing images (8 image types)
- **Multiple Sizes**: 4:3, 16:9, square, and custom dimensions
- **Brand Customization**: Colors, fonts, logos, and styling

### 🎬 Video & Documentation
- **Instructional Video Studio**: Generate tutorial videos with narration
- **PDF Guide Generator**: Professional user manuals with screenshots
- **Setup Instructions**: Quick-start guides for customers

### 📦 Export & Distribution
- **Product Export Center**: Complete digital product packages
- **ZIP Packaging**: Organized folder structure for marketplaces
- **Individual Downloads**: Separate file access

## Quick Start

### Prerequisites
- Python 3.11+
- Google AI Studio API key (Gemini)

### Local Development

1. **Clone the repository**
```bash
git clone <your-repo-url>
cd ai-excel-product-studio
```

2. **Install dependencies**
```bash
pip install -r requirements.txt
```

3. **Configure API key**
Create `.streamlit/secrets.toml`:
```toml
GEMINI_API_KEY = "your_actual_api_key_here"
GEMINI_MODEL = "gemini-2.0-flash-exp"
```

Or set environment variable:
```bash
export GEMINI_API_KEY="your_api_key_here"
```

4. **Run the application**
```bash
streamlit run app.py
```

5. **Open in browser**
Navigate to `http://localhost:8501`

### Streamlit Community Cloud Deployment

1. Push to GitHub
2. Connect repository to [Streamlit Community Cloud](https://share.streamlit.io)
3. Add secrets in app settings:
```toml
GEMINI_API_KEY = "your_actual_api_key_here"
```
4. Deploy!

## Project Structure

```
ai-excel-product-studio/
├── app.py                 # Main Streamlit application
├── config.py              # Configuration management
├── requirements.txt       # Python dependencies
├── README.md             # This file
├── .gitignore            # Git ignore rules
├── .streamlit/
│   └── config.toml       # Streamlit configuration
├── engines/              # Core processing engines
│   ├── ai_engine.py         # Gemini API integration
│   ├── specification_engine.py # Workbook specification handling
│   ├── excel_engine.py      # Excel generation (OpenPyXL)
│   ├── formula_engine.py    # Formula templates & validation
│   ├── chart_engine.py      # Chart creation & recommendations
│   ├── preview_engine.py    # Workbook preview rendering
│   ├── image_engine.py      # Marketing image generation
│   ├── video_engine.py      # Tutorial video generation
│   ├── pdf_engine.py        # PDF guide generation
│   ├── validation_engine.py # Workbook validation
│   └── export_engine.py     # Product packaging
├── modules/              # Streamlit UI modules
│   ├── home.py              # Dashboard
│   ├── create_workbook.py   # AI Spreadsheet Creator
│   ├── reference_builder.py # Reference Image Builder
│   ├── workbook_editor.py   # Upload & AI Editor
│   ├── dashboard_studio.py  # Dashboard & Chart Studio
│   ├── thumbnail_studio.py  # Etsy Thumbnail Studio
│   ├── video_studio.py      # Instructional Video Studio
│   ├── pdf_generator.py     # PDF Guide Generator
│   ├── export_center.py     # Product Export Center
│   └── settings.py          # Configuration
├── prompts/              # AI prompt templates
├── utils/                # Utility functions
│   ├── security.py          # File validation & security
│   ├── validators.py        # Specification validation
│   └── helpers.py           # Common helpers
├── tests/                # Unit tests
└── assets/               # Fonts, logos, etc.
```

## Usage Guide

### Creating Your First Workbook

1. Go to **AI Spreadsheet Creator**
2. Fill in:
   - **Product Name**: "Monthly Budget Tracker"
   - **Description**: "Track income and expenses with automated calculations"
   - **Detailed Requirements**: "Create sheets for Transactions, Budget, and Dashboard. Transactions: date, category, amount, type. Budget: category, budgeted, actual, variance. Dashboard: KPIs for income, expenses, savings rate."
3. Select theme, currency, and options
4. Click **Generate Workbook**
5. Review specification, then click **Generate Excel Workbook**
6. Download your `.xlsx` file!

### Building from Reference Images

1. Go to **Reference Image Builder**
2. Upload 1-10 screenshots of spreadsheets/dashboards
3. Add any additional requirements
4. Click **Analyze Images & Generate Workbook**
5. Review and generate the Excel file

### Editing Existing Workbooks

1. Go to **Upload & Improve Workbook**
2. Upload your `.xlsx` file
3. Use the **AI Chat** to request changes:
   - "Add a monthly trend chart"
   - "Change theme to sage green"
   - "Add low stock warning to Inventory"
4. Click **Apply Changes**
5. Download the updated workbook

### Generating Marketing Materials

1. Go to **Etsy Thumbnail Studio**
2. Configure brand name, product title, and theme
3. Select image types to generate
4. Click **Generate All Selected Images**
5. Download individually or as ZIP

### Creating Tutorial Videos

1. Go to **Instructional Video Studio**
2. Configure duration, style, and options
3. Click **Generate Tutorial Video**
4. Download video (MP4) and script (TXT)

### Generating PDF Guides

1. Go to **PDF Guide Generator**
2. Select sections to include
3. Click **Generate PDF Guide**
4. Download User Guide and Setup Instructions

### Packaging Complete Products

1. Go to **Product Export Center**
2. Verify all components are generated
3. Select what to include
4. Click **Create Complete Package**
5. Download the ZIP file for marketplace upload

## Configuration

### Environment Variables

| Variable | Description | Default |
|----------|-------------|---------|
| `GEMINI_API_KEY` | Google AI Studio API key | Required |
| `GEMINI_MODEL` | Gemini model to use | `gemini-2.0-flash-exp` |
| `GEMINI_TIMEOUT` | Request timeout (seconds) | `60` |
| `MAX_UPLOAD_SIZE_MB` | Max file upload size | `50` |
| `ENABLE_VIDEO_GENERATION` | Enable video features | `true` |
| `DEBUG_MODE` | Enable debug logging | `false` |

### Streamlit Secrets (for Cloud Deployment)

```toml
GEMINI_API_KEY = "your_actual_api_key_here"
GEMINI_MODEL = "gemini-2.0-flash-exp"
GEMINI_TIMEOUT = 60
MAX_UPLOAD_SIZE_MB = 50
ENABLE_VIDEO_GENERATION = true
DEBUG_MODE = false
```

## Supported Platforms

The generated workbooks work with:
- ✅ Microsoft Excel 2016+ (Windows/Mac)
- ✅ Microsoft Excel 365
- ✅ Google Sheets (Web, iOS, Android)
- ✅ LibreOffice Calc 7.0+
- ⚠️ Apple Numbers 10.0+ (limited formula support)
- ✅ Excel Online

## Formula Support

The engine supports 50+ Excel functions:
- **Math**: SUM, SUMIF, SUMIFS, ROUND, AVERAGE, COUNT, MIN, MAX
- **Logical**: IF, IFERROR, IFS, AND, OR, SWITCH
- **Lookup**: VLOOKUP, XLOOKUP, INDEX, MATCH
- **Date/Time**: TODAY, NOW, DATE, EOMONTH, WORKDAY, DATEDIF
- **Text**: CONCAT, TEXT, LEFT, RIGHT, TRIM, SUBSTITUTE
- **Financial**: PMT, PV, FV, NPV
- **Information**: ISBLANK, ISERROR, ISNUMBER, ISTEXT
- **Modern Arrays**: FILTER, SORT, UNIQUE (Excel 365/2021+)

## Testing

Run the test suite:
```bash
pytest tests/ -v
```

Run specific test file:
```bash
pytest tests/test_excel.py -v
pytest tests/test_formulas.py -v
pytest tests/test_validation.py -v
pytest tests/test_export.py -v
```

## Known Limitations

1. **Video Generation**: Requires FFmpeg installed on the system. On Streamlit Cloud, video rendering falls back to script-only mode.
2. **Formula Recalculation**: OpenPyXL doesn't calculate formulas. Values show as formulas until opened in Excel/Sheets.
3. **Large Workbooks**: Performance may degrade with >20 sheets or >10,000 rows per sheet.
4. **Google Sheets Compatibility**: Some advanced functions (XLOOKUP, dynamic arrays) may not work in Google Sheets.
5. **Charts**: Chart rendering for preview requires matplotlib fallback; actual charts render in Excel.

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Run tests: `pytest tests/ -v`
5. Submit a pull request

## License

MIT License - see LICENSE file for details.

## Support

- **Documentation**: Check the generated PDF guides
- **Issues**: GitHub Issues
- **Discussions**: GitHub Discussions

## Acknowledgments

- Google Gemini AI for intelligent workbook generation
- OpenPyXL for Excel file manipulation
- Streamlit for the web framework
- ReportLab for PDF generation
- MoviePy for video generation
- PIL/Pillow for image processing
