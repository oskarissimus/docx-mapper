# docx-bbox

Maps DOCX document nodes (page, paragraph, run, table cell) to PDF bounding boxes using LibreOffice (`soffice`) as renderer and PyMuPDF as a PDF text extractor.

## Requirements
- Python 3.9+
- LibreOffice (`soffice`) available on PATH
- `uv` for dependency management (optional but recommended)

## Install with uv
```bash
uv pip install -e .
```

## CLI
```bash
docx-bbox input.docx --out out.json
```

Outputs a JSON with bbox per node id.

## Notes
- Mapping runs/paragraphs to PDF relies on matching text substrings in order with tolerance.
- Tables are mapped via cell text aggregation (merged cell detection is best-effort).