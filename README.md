# PDF to Word Converter

A Flask web app that converts uploaded PDFs to **DOCX** or **plain text**. Layout-aware conversion uses `pdf2docx`; text-only and OCR fallbacks use PyMuPDF and optional Tesseract.

No LLM or cloud conversion API is required.

## Features

- Drag-and-drop UI (inline HTML)
- Modes: smart layout, text extract, OCR
- Outputs `.docx` or `.txt` (50 MB upload cap)
- In-memory download tokens

## Technology stack

Python, Flask, PyMuPDF, pdf2docx, python-docx, Pillow, pytesseract

## Installation

```bash
git clone https://github.com/hamza2324/PDF-TO-WORD-COVERTER-TOOL.git
cd PDF-TO-WORD-COVERTER-TOOL
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

OCR needs a local Tesseract install on PATH.

## Usage

```bash
python app.py
```

Default port: `5050` (`PORT` env overrides). Health: `GET /health`.

| Method | Path | Description |
| --- | --- | --- |
| GET | `/` | Converter UI |
| POST | `/convert` | Upload PDF (`file`, `mode`, `format`) |
| GET | `/download/<token>` | One-time download |

## Limitations

- Password-protected PDFs are rejected.
- OCR quality depends on Tesseract and scan quality.
