---
name: pdf-word-reader-zh
description: End-to-end document understanding for `.pdf`, `.docx`, and `.pptx` (auto convert to PDF). Use when users ask to read, summarize, extract, analyze, or fully understand document content with evidence-based chunk citations.
---

# PDF Word Reader ZH

## Quick Start

Run one command from the skill directory:

```bash
python scripts/prepare_document_context.py "<input-file>" --output-dir "output/document-understanding"
```

Supported input types:

- `.pdf`
- `.docx`
- `.pptx` (converted to PDF automatically)

## Output Files

- `01_extracted.json`: structured extraction result
- `02_chunks.json`: long-text chunks with IDs (`C001`, `C002`, ...)
- `03_understanding_report.md`: analysis scaffold with evidence index

## Common Options

- `--disable-ocr`: disable OCR fallback
- `--max-pages N`: fast preview on first N pages
- `--fail-on-empty`: fail fast if no text extracted

## Dependencies

Install in one step:

```bash
python -m pip install -r requirements.txt
```

System tools for best results:

- `tesseract` + Chinese language pack (`chi_sim`) for OCR
- `pdftoppm` (Poppler)
- For PPTX conversion: `soffice` (LibreOffice) or Microsoft PowerPoint on Windows

## Analysis Rule

When producing final conclusions:

- Read all chunks before final summary.
- Cite chunk IDs for key claims, e.g. `[C003][C011]`.
- Separate facts from assumptions.