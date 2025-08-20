from __future__ import annotations

import json
import os
import shutil
import tempfile
from typing import Dict, List, Optional, Tuple

import docx  # python-docx

from .soffice import convert_to_pdf
from .pdf_map import load_pdf_words, find_text_segments_across_pages, approximate_boxes_for_text, normalize_text


def _serialize_bbox(bbox: Optional[Tuple[float, float, float, float]]):
    if bbox is None:
        return None
    x0, y0, x1, y1 = bbox
    return [float(x0), float(y0), float(x1), float(y1)]


def _union_page_boxes(segments: List[Dict]) -> Dict[int, Tuple[float, float, float, float]]:
    by_page: Dict[int, List[Tuple[float, float, float, float]]] = {}
    for seg in segments:
        page = seg["page_number"]
        bbox = seg["bbox"]
        if bbox is None:
            continue
        by_page.setdefault(page, []).append(bbox)
    result: Dict[int, Tuple[float, float, float, float]] = {}
    for page, boxes in by_page.items():
        x0 = min(b[0] for b in boxes)
        y0 = min(b[1] for b in boxes)
        x1 = max(b[2] for b in boxes)
        y1 = max(b[3] for b in boxes)
        result[page] = (x0, y0, x1, y1)
    return result


def _build_paragraph_to_cell_id_map(document: docx.document.Document) -> Dict[int, str]:
    mapping: Dict[int, str] = {}
    for table_index, table in enumerate(document.tables):
        for row_index, row in enumerate(table.rows):
            for col_index, cell in enumerate(row.cells):
                cell_id = f"cell:{table_index}:{row_index}:{col_index}"
                for p in cell.paragraphs:
                    mapping[id(p._p)] = cell_id
    return mapping


def _collect_all_paragraphs(document: docx.document.Document) -> List[docx.text.paragraph.Paragraph]:
    """Return a list of all paragraphs including those inside table cells.

    Note: Order may not strictly reflect visual flow when tables are present.
    """
    all_paragraphs: List[docx.text.paragraph.Paragraph] = list(document.paragraphs)
    seen_xml_ids = {id(p._p) for p in all_paragraphs}
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if id(p._p) not in seen_xml_ids:
                        seen_xml_ids.add(id(p._p))
                        all_paragraphs.append(p)
    return all_paragraphs


def map_document_bboxes(
    docx_path: str,
    soffice_timeout: int = 180,
    keep_pdf: bool = False,
    workdir: Optional[str] = None,
) -> Dict:
    """Map DOCX nodes (pages, paragraphs, runs, table cells) to bounding boxes in the rendered PDF.

    Returns a JSON-serializable dict containing lists of node mappings.
    """
    # Convert to PDF via soffice
    temp_dir: Optional[str] = None
    try:
        pdf_out_dir = workdir
        pdf_path, temp_dir = convert_to_pdf(docx_path, output_dir=pdf_out_dir, timeout=soffice_timeout)

        # Index PDF words
        words_by_page, page_rects = load_pdf_words(pdf_path)

        # Load DOCX structure
        document = docx.Document(docx_path)
        para_to_cell = _build_paragraph_to_cell_id_map(document)

        result = {
            "pages": [],
            "paragraphs": [],
            "runs": [],
            "cells": [],
            "meta": {
                "docx_path": os.path.abspath(docx_path),
                "pdf_path": os.path.abspath(pdf_path),
            },
        }

        # Pages
        for page_number, rect in page_rects.items():
            result["pages"].append(
                {
                    "id": f"page:{page_number}",
                    "page_number": page_number,
                    "bbox": _serialize_bbox(rect),
                }
            )

        # Sequential mapping cursor
        current_page = 1
        current_word_idx = 0

        # Pre-collect cell aggregations
        cell_boxes: Dict[str, List[Dict]] = {}

        # Map paragraphs and runs (include paragraphs from table cells)
        all_paragraphs = _collect_all_paragraphs(document)
        for para_index, paragraph in enumerate(all_paragraphs):
            paragraph_text = normalize_text(paragraph.text)
            paragraph_segments: List[Dict] = []

            # Map runs within paragraph, aggregating into paragraph segments
            run_boxes_in_para: List[Dict] = []
            for run_index, run in enumerate(paragraph.runs):
                run_text = normalize_text(run.text)
                if not run_text:
                    continue
                segments, current_page, current_word_idx = find_text_segments_across_pages(
                    words_by_page, run_text, current_page, current_word_idx
                )
                # Fallback to approximate matching if nothing found
                if not segments:
                    segments, current_page, current_word_idx = approximate_boxes_for_text(
                        words_by_page, run_text, current_page, current_word_idx
                    )

                run_boxes_in_para.extend(segments)

                # Emit run record (possibly multi-page)
                if segments:
                    by_page_union = _union_page_boxes(segments)
                    for pg, bbox in by_page_union.items():
                        result["runs"].append(
                            {
                                "id": f"run:{para_index}:{run_index}:{pg}",
                                "paragraph_index": para_index,
                                "run_index": run_index,
                                "page_number": pg,
                                "text": run_text,
                                "bbox": _serialize_bbox(bbox),
                            }
                        )

            # Paragraph record
            if run_boxes_in_para:
                paragraph_segments = run_boxes_in_para
                by_page_union = _union_page_boxes(paragraph_segments)
                for pg, bbox in by_page_union.items():
                    result["paragraphs"].append(
                        {
                            "id": f"paragraph:{para_index}:{pg}",
                            "paragraph_index": para_index,
                            "page_number": pg,
                            "text": paragraph_text,
                            "bbox": _serialize_bbox(bbox),
                        }
                    )

            # Aggregate into cell if applicable
            para_cell_id = para_to_cell.get(id(paragraph._p))
            if para_cell_id and run_boxes_in_para:
                cell_boxes.setdefault(para_cell_id, []).extend(run_boxes_in_para)

        # Emit cells
        for cell_id, segments in cell_boxes.items():
            by_page_union = _union_page_boxes(segments)
            for pg, bbox in by_page_union.items():
                result["cells"].append(
                    {
                        "id": f"{cell_id}:{pg}",
                        "page_number": pg,
                        "bbox": _serialize_bbox(bbox),
                    }
                )

        return result
    finally:
        # Cleanup temp dir unless requested to keep
        if temp_dir and not keep_pdf:
            try:
                shutil.rmtree(temp_dir)
            except Exception:
                pass

