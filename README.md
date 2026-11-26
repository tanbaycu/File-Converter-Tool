# File Converter Tool v2.0

[![CI](https://github.com/tanbaycu/File-Converter-Tool/actions/workflows/ci.yml/badge.svg)](https://github.com/tanbaycu/File-Converter-Tool/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

> **Modular Python CLI & library for converting between TXT, Markdown, HTML, CSV, JSON, DOCX, XLSX, and PDF — with zero-dependency core conversions and batch directory support.**

---

## Supported Conversion Matrix

| Source | Targets |
| --- | --- |
| **TXT** | `md`, `html`, `docx`, `pdf` |
| **MD** | `txt`, `html` |
| **HTML** | `txt`, `md` |
| **CSV** | `json`, `md`, `html`, `xlsx` |
| **JSON** | `csv` |
| **XLSX** | `csv`, `json` |
| **DOCX** | `txt`, `pdf` |
| **PDF** | `txt`, `html`, `docx` |

*Core `TXT`, `MD`, `HTML`, `CSV`, and `JSON` conversions run purely on the Python standard library; optional rich-document formats (`DOCX`, `XLSX`, `PDF`) load dependencies lazily.*

---

## Quickstart

```bash
git clone https://github.com/tanbaycu/File-Converter-Tool.git
cd File-Converter-Tool
pip install -r requirements.txt
```

### CLI Usage

```bash
# List all supported routes
python converter.py --list-formats

# Convert a single file
python converter.py ./notes.md --to html -o ./notes.html

# Batch convert a folder
python converter.py ./docs --batch --to pdf --output ./converted

# Launch interactive mode
python converter.py
```

---

## Testing

```bash
pip install -r requirements-dev.txt
ruff check .
pytest -v
```

Licensed under the [MIT License](LICENSE). See [SECURITY.md](SECURITY.md) for details.
