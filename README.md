# Walmart PO Batch Processor - Web App

## What it does
Upload Walmart PO RTF files → get a standardized Excel workbook with all PO data organized by factory.

## How to deploy (Streamlit Cloud - FREE)

1. Fork/push this code to a GitHub repository
2. Go to https://streamlit.io/cloud
3. Sign in with GitHub
4. Click "New app" → select your repo → set Main file path to `app.py`
5. Deploy!
6. Share the resulting URL with your colleagues

Live demo URL after deploy: `https://your-app-name.streamlit.app`

## Local development
```bash
pip install -r requirements.txt
streamlit run app.py
```

## File structure
- `app.py` — Streamlit web interface (upload RTF → download XLSX)
- `batch_processor.py` — Core Excel generation logic
- `rtf_parser.py` — Cross-platform RTF-to-text converter (uses `striprtf`)
- `Walmart_PO_Template_Test.xlsx` — Excel template with headers & formatting
- `requirements.txt` — Python dependencies
