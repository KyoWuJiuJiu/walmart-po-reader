# Walmart PO Batch Processor

**Upload Walmart PO RTF files → get a standardized Excel workbook with all PO data organized by factory.**

A standalone web app for Kyo's team to process Walmart Import Purchase Orders. No installation needed — just open the URL in a browser.

## 🌐 Live App (Streamlit Cloud)

[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://walmart-po-reader.streamlit.app)

After deploying (see below), share the URL with your colleagues. They upload `.rtf` files and download the Excel — that's it.

## 🚀 Deploy (one-time, 2 minutes)

1. Go to **[streamlit.io/cloud](https://streamlit.io/cloud)** and sign in with GitHub
2. Click **"New app"** → select `KyoWuJiuJiu/walmart-po-reader`
3. Set **Main file path** → `app.py`
4. Click **"Deploy!"**
5. ✅ Done! Live at `https://walmart-po-reader.streamlit.app`

## 📦 What it produces

The Excel workbook has 4+ sheets:
- **PO Information** — all line items from the uploaded POs
- **Item Material Breakdown** — HTS codes, materials, classifier info
- **Each CDU Breakdown** — child-item details with quantities
- **出货清单** (one per factory) — shipping manifest ready for export

## 💻 Local development

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 📁 File structure

```
├── app.py                   # Streamlit web UI (upload → download)
├── batch_processor.py       # Core Excel generation engine
├── rtf_parser.py            # RTF-to-text converter (cross-platform)
├── Walmart_PO_Template_Test.xlsx  # Excel template with headers & formatting
├── requirements.txt         # Python deps: streamlit, openpyxl, striprtf
└── *.rtf                    # Sample PO files for testing
```

## 🔧 Tech

- **Python 3** — backend processing
- **Streamlit** — web UI framework
- **openpyxl** — Excel generation
- **striprtf** — RTF parsing (pure Python, no system deps)

---

Made with ❤️ for Kyo's team · [GitHub](https://github.com/KyoWuJiuJiu/walmart-po-reader)
