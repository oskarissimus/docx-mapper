docbbox

Map DOCX document nodes (page, paragraph, run, table cell) to bounding boxes in the rendered PDF using soffice (LibreOffice) and PyMuPDF.

Usage:

```bash
uv run docbbox map input.docx --out mapping.json
```

Requirements:
- LibreOffice `soffice` installed and on PATH (or set `SOFFICE_PATH`)
- Python 3.9+
- `uv` recommended for dependency management

Install deps:

```bash
uv sync
```

CLI help:

```bash
uv run docbbox --help
```