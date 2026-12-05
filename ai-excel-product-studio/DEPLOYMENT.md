# AI Excel Product Studio - Deployment Guide

## Complete Project Structure

```
ai-excel-product-studio/
├── app.py                      # Main Streamlit application entry point
├── config.py                   # Configuration management
├── requirements.txt            # Python dependencies
├── pyproject.toml             # Project metadata
├── packages.txt               # System packages for Streamlit Cloud
├── README.md                  # User documentation
├── DEPLOYMENT.md              # This file
├── .gitignore                 # Git ignore rules
├── .streamlit/
│   └── config.toml            # Streamlit configuration
├── engines/                   # Core processing engines (10 engines)
│   ├── __init__.py            # Engine exports
│   ├── ai_engine.py           # Gemini API integration
│   ├── specification_engine.py # Workbook spec handling
│   ├── excel_engine.py        # Excel generation (OpenPyXL)
│   ├── formula_engine.py      # Formula templates & validation
│   ├── chart_engine.py        # Chart creation & recommendations
│   ├── preview_engine.py      # Workbook preview rendering
│   ├── image_engine.py        # Marketing image generation
│   ├── video_engine.py        # Tutorial video generation
│   ├── pdf_engine.py          # PDF guide generation
│   ├── validation_engine.py   # Workbook validation
│   └── export_engine.py       # Product packaging
├── modules/                   # Streamlit UI modules (11 modules)
│   ├── __init__.py
│   ├── home.py                # Dashboard
│   ├── create_workbook.py     # AI Spreadsheet Creator
│   ├── reference_builder.py   # Reference Image Builder
│   ├── workbook_editor.py     # Upload & AI Editor
│   ├── dashboard_studio.py    # Dashboard & Chart Studio
│   ├── thumbnail_studio.py    # Etsy Thumbnail Studio
│   ├── video_studio.py        # Instructional Video Studio
│   ├── pdf_generator.py       # PDF Guide Generator
│   ├── export_center.py       # Product Export Center
│   └── settings.py            # Configuration
├── prompts/                   # AI prompt templates
│   ├── __init__.py
│   ├── workbook_prompt.py
│   ├── image_analysis_prompt.py
│   ├── edit_prompt.py
│   ├── dashboard_prompt.py
│   └── tutorial_prompt.py
├── utils/                     # Utility functions
│   ├── __init__.py
│   ├── security.py            # File validation & security
│   ├── validators.py          # Specification validation
│   └── helpers.py             # Common helpers
├── tests/                     # Unit tests (4 test files)
│   ├── test_excel.py
│   ├── test_formulas.py
│   ├── test_validation.py
│   └── test_export.py
└── assets/
    └── fonts/
        └── README.md          # Font installation guide
```

## Quick Start Commands

### Local Development
```bash
# 1. Clone and navigate
git clone <your-repo>
cd ai-excel-product-studio

# 2. Install dependencies
pip install -r requirements.txt

# 3. Set up API key (choose one)
# Option A: Environment variable
export GEMINI_API_KEY="your_api_key_here"

# Option B: Streamlit secrets (create .streamlit/secrets.toml)
echo 'GEMINI_API_KEY = "your_actual_api_key_here"' > .streamlit/secrets.toml

# 4. Run application
streamlit run app.py
```

### Streamlit Community Cloud Deployment

1. **Push to GitHub**
   ```bash
   git init
   git add .
   git commit -m "Initial commit: AI Excel Product Studio"
   git remote add origin <your-github-repo>
   git push -u origin main
   ```

2. **Deploy on Streamlit Cloud**
   - Go to https://share.streamlit.io
   - Click "New app"
   - Select your repository
   - Main file: `app.py`
   - Click "Advanced settings" → Add secrets:
     ```toml
     GEMINI_API_KEY = "your_actual_api_key_here"
     GEMINI_MODEL = "gemini-2.0-flash-exp"
     ```
   - Click "Deploy"

3. **Required System Packages** (auto-installed from `packages.txt`)
   - ffmpeg (video generation)
   - libreoffice (formula recalculation - optional)
   - fonts-dejavu-core, fonts-liberation (image generation)

## API Key Setup

### Get Gemini API Key
1. Go to https://aistudio.google.com/apikey
2. Sign in with Google account
3. Click "Create API Key"
4. Copy the key

### Configure in Application
**Local:** Set `GEMINI_API_KEY` environment variable or use `.streamlit/secrets.toml`

**Streamlit Cloud:** Add to app secrets in dashboard

## Testing

```bash
# Run all tests
pytest tests/ -v

# Run specific test modules
pytest tests/test_excel.py -v
pytest tests/test_formulas.py -v
pytest tests/test_validation.py -v
pytest tests/test_export.py -v

# With coverage
pytest tests/ --cov=engines --cov=modules --cov=utils
```

## Key Features Verification Checklist

- [ ] **AI Spreadsheet Creator**: Text-to-workbook generation
- [ ] **Reference Image Builder**: Image analysis to workbook
- [ ] **Upload & Improve**: Existing workbook enhancement
- [ ] **AI Workbook Editor**: Chat-based editing
- [ ] **Dashboard & Chart Studio**: KPIs, charts, dashboards
- [ ] **Etsy Thumbnail Studio**: 8 marketing image types
- [ ] **Instructional Video Studio**: Tutorial video + script
- [ ] **PDF Guide Generator**: User manual + setup guide
- [ ] **Product Export Center**: Complete ZIP packaging
- [ ] **Settings**: API key, model, theme configuration

## Known Limitations & Workarounds

| Limitation | Workaround |
|------------|------------|
| Video generation needs FFmpeg | Install `ffmpeg` system package; falls back to script-only on Cloud |
| Formulas not recalculated | Open in Excel/Sheets to calculate; LibreOffice optional |
| Large workbooks slow | Keep <20 sheets, <10K rows per sheet |
| Google Sheets compatibility | Use VLOOKUP instead of XLOOKUP for compatibility |
| Chart preview limited | Charts render correctly in Excel; preview uses matplotlib |

## File Size Limits

- **Upload**: 50 MB default (configurable via `MAX_UPLOAD_SIZE_MB`)
- **Images**: 20 MB per image, max 10 images
- **Video**: Falls back to script if >60 seconds or FFmpeg unavailable
- **Export ZIP**: No hard limit, but keep reasonable for marketplace

## Security Features

- API key never exposed in UI, logs, or downloads
- File type validation (MIME + extension)
- Path traversal protection
- Session-isolated file storage
- No execution of user-uploaded code
- Secure temporary file cleanup

## Support & Troubleshooting

### Common Issues

**AI not working?**
- Check API key in Settings → Test Connection
- Verify model name in supported list
- Check quota at Google AI Studio

**Workbook generation fails?**
- Simplify prompt, reduce worksheet count
- Check validation errors in output
- Try sample templates first

**Video won't generate?**
- Install ffmpeg: `apt-get install ffmpeg`
- On Streamlit Cloud, video falls back to script-only
- Check video_engine.py for detailed errors

**Images look wrong?**
- Add fonts to `assets/fonts/` directory
- Check theme color configuration
- Verify PIL/Pillow installation

### Logs & Debugging
```bash
# Enable debug mode
export DEBUG_MODE=true
streamlit run app.py

# Check logs in terminal
# Streamlit Cloud: Check "Manage app" → "Logs"
```

## Version History

- **v1.0.0** (2025): Initial release
  - Complete AI workbook generation pipeline
  - 10 processing engines
  - 11 UI modules
  - Full export pipeline
  - Comprehensive test suite

## License

MIT License - Free for commercial use.

## Support

- **Documentation**: See `README.md` and generated PDF guides
- **Issues**: GitHub Issues
- **Discussions**: GitHub Discussions

---

**Built with**: Streamlit, Google Gemini AI, OpenPyXL, ReportLab, MoviePy, Pillow, Plotly