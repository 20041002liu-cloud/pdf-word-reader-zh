# pdf-word-reader-zh

中文 | English

## 中文简介

`pdf-word-reader-zh` 是一个面向文档理解的技能，支持从指定文件路径出发，对以下文件进行结构化提取与完整理解准备：

- PDF (`.pdf`)
- Word (`.docx`)
- PowerPoint (`.pptx`，自动转换为 PDF 后处理)

该技能会输出可追溯证据分块，适合用于长文档阅读、报告提炼、研究材料分析等场景。

## English Overview

`pdf-word-reader-zh` is a document-understanding skill that turns a file path into structured extraction and analysis-ready context.

Supported file types:

- PDF (`.pdf`)
- Word (`.docx`)
- PowerPoint (`.pptx`, auto-converted to PDF before processing)

It produces chunked evidence outputs for traceable conclusions in long-document analysis.

## 核心功能 | Core Features

- OCR fallback for low-text PDF pages
- Paragraph and table extraction for DOCX
- PPTX to PDF conversion pipeline (then PDF extraction)
- Long-text chunking with chunk IDs (`C001`, `C002`, ...)
- Auto-generated understanding scaffold report

## 安装依赖 | Installation

```bash
python -m pip install -r requirements.txt
```

Optional but recommended system tools:

- `tesseract` + Chinese language pack (`chi_sim`)
- `pdftoppm` (Poppler)
- `soffice` (LibreOffice) for PPTX->PDF conversion

On Windows, Microsoft PowerPoint + `pywin32` can also be used for PPTX conversion.

## 快速使用 | Quick Start

```bash
python scripts/prepare_document_context.py "<input-file>" --output-dir "output/document-understanding"
```

Example:

```bash
python scripts/prepare_document_context.py "./example.pdf" --output-dir "./out"
```

## 输出文件 | Output Files

The command writes:

- `01_extracted.json`: extracted structure and raw text
- `02_chunks.json`: chunked evidence units
- `03_understanding_report.md`: analysis scaffold and evidence index

## 常用参数 | Common Options

- `--disable-ocr`: disable OCR fallback
- `--max-pages N`: process only first N pages
- `--fail-on-empty`: fail if no text is extracted

## 目录结构 | Structure

```text
pdf-word-reader-zh/
├─ SKILL.md
├─ README.md
├─ requirements.txt
├─ agents/
│  └─ openai.yaml
└─ scripts/
   ├─ prepare_document_context.py
   ├─ extract_pdf.py
   └─ extract_docx.py
```

## License

Use according to your project policy.