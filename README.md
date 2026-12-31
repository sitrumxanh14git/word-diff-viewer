# word-diff-viewer

[![CI](https://github.com/sitrumxanh14git/word-diff-viewer/actions/workflows/ci.yml/badge.svg)](https://github.com/sitrumxanh14git/word-diff-viewer/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

A local web application and Python OOXML diff engine for inspecting structural and formatting differences between Microsoft Word (`.docx`) revisions.

## Key Capabilities

- **Deep OOXML Comparison (`docx_engine.py`):** Compares paragraphs, inline runs, tables, styles, numbering, headers/footers, and layout metadata directly from `.docx` XML.
- **Interactive Side-by-Side Web UI (`static/`):** Drag-and-drop revision comparison with change filtering, navigation jump-list, and visual highlighting.
- **Zero Cloud Upload:** Runs 100% locally in Python (`app.py`), keeping sensitive documents completely offline.

## Quick Start

```bash
pip install -r requirements.txt
python app.py
```

Open `http://127.0.0.1:5000` in your browser and select two `.docx` files to compare.

## Running Tests

```bash
pytest -v test_engine.py
```
