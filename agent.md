# Agent Guide

## Project overview

This repository contains a Streamlit application for generating BCBS IDR justification letters. The main application is `bcbs_idr_app.py`. It:

- accepts EOB and medical-record PDFs;
- extracts text directly with `pdfplumber` or falls back to EasyOCR;
- generates summaries and justification text with Gemini or Hugging Face;
- exports the result as DOCX or PDF.

## Development setup

Use Python 3.10 or newer. Install dependencies with:

```powershell
python -m pip install -r requirements.txt
```

Run the application with:

```powershell
python -m streamlit run bcbs_idr_app.py
```

The app reads these values from `.streamlit/secrets.toml`:

- `GEMINI_API_KEY`
- `HF_TOKEN`
- `HF_MODEL` (optional)

Never commit secret values, patient records, uploaded PDFs, or generated documents containing protected health information.

## Change guidelines

- Keep changes focused and preserve the existing Streamlit workflow unless the task explicitly requires a redesign.
- Treat uploaded files as file-like objects. Reset their position with `seek(0)` before reading them again.
- Preserve the direct-text extraction path and the OCR fallback when changing PDF handling.
- Keep Gemini and Hugging Face fallback behavior intact unless the task specifically changes provider behavior.
- Escape or sanitize model-generated text before passing it to ReportLab markup.
- Do not log API keys, raw medical-record text, EOB contents, or other sensitive patient data.
- Avoid adding dependencies when the standard library or an existing dependency is sufficient. If a dependency changes, update `requirements.txt`.
- Prefer small, testable helper functions over adding more top-level UI logic.

## Validation

There is currently no automated test suite. At minimum, run a syntax check after editing Python code:

```powershell
python -m py_compile bcbs_idr_app.py
```

For behavior changes, start the Streamlit app and manually verify the affected flow. When relevant, check:

- digital PDF extraction;
- scanned PDF OCR fallback;
- missing or invalid API credentials;
- Gemini-to-Hugging-Face fallback behavior;
- DOCX and PDF generation;
- session-state actions such as editing, reverting, and downloading.

Use synthetic or de-identified documents for testing.

## Repository hygiene

- Do not edit or commit files inside `venv/`.
- Do not commit `.streamlit/secrets.toml`, `.env`, caches, generated output, or test documents with sensitive data.
- Preserve unrelated user changes in the working tree.
