"""docx_bbox

Map DOCX document nodes (page, paragraph, run, table cell) to bounding boxes
by exporting to PDF via LibreOffice (soffice) and analyzing with PyMuPDF.
"""

from .mapper import DocxBBoxMapper, map_docx_to_bboxes

__all__ = [
    "DocxBBoxMapper",
    "map_docx_to_bboxes",
]

"""docx_bbox

Map DOCX document nodes (page, paragraph, run, table cell) to bounding boxes
by exporting to PDF via LibreOffice (soffice) and analyzing with PyMuPDF.
"""

from .mapper import DocxBBoxMapper, map_docx_to_bboxes

__all__ = [
    "DocxBBoxMapper",
    "map_docx_to_bboxes",
]

