import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import fitz  # PyMuPDF
from docx import Document


@dataclass
class WordSpan:
    text: str
    page_index: int
    bbox: Tuple[float, float, float, float]  # (x0, y0, x1, y1)


def export_docx_to_pdf(docx_path: str, soffice_path: str = "soffice") -> str:
    if not shutil.which(soffice_path):
        raise RuntimeError(
            f"LibreOffice 'soffice' not found at '{soffice_path}'. Ensure it is installed and on PATH."
        )

    input_path = Path(docx_path).resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"DOCX file not found: {input_path}")

    with tempfile.TemporaryDirectory(prefix="docx_bbox_") as tmpdir:
        command = [
            soffice_path,
            "--headless",
            "--invisible",
            "--nologo",
            "--nodefault",
            "--nolockcheck",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            str(input_path),
        ]
        try:
            subprocess.run(command, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        except subprocess.CalledProcessError as exc:
            raise RuntimeError(
                f"Failed to convert DOCX to PDF via soffice. stderr: {exc.stderr.decode(errors='ignore')}"
            ) from exc

        converted_pdf = Path(tmpdir) / (input_path.stem + ".pdf")
        if not converted_pdf.exists():
            # Some LibreOffice versions output uppercase or different naming; search for any PDF
            pdf_files = list(Path(tmpdir).glob("*.pdf"))
            if not pdf_files:
                raise RuntimeError("DOCX to PDF conversion succeeded but no PDF was produced.")
            converted_pdf = pdf_files[0]

        # Move to a stable temp file we manage
        final_tmp = Path(tempfile.mkstemp(prefix="docx_bbox_", suffix=".pdf")[1])
        shutil.copyfile(converted_pdf, final_tmp)
        return str(final_tmp)


def get_pdf_words_by_page(pdf_path: str) -> List[List[WordSpan]]:
    doc = fitz.open(pdf_path)
    all_pages: List[List[WordSpan]] = []
    for page_index in range(len(doc)):
        page = doc[page_index]
        words = page.get_text("words")  # list of (x0,y0,x1,y1, word, block_no, line_no, word_no)
        spans: List[WordSpan] = []
        for x0, y0, x1, y1, wtext, *_ in words:
            spans.append(WordSpan(text=wtext, page_index=page_index, bbox=(x0, y0, x1, y1)))
        all_pages.append(spans)
    doc.close()
    return all_pages


_token_re = re.compile(r"\w+", re.UNICODE)


def tokenize(text: str) -> List[str]:
    if not text:
        return []
    # Normalize hyphenated words and whitespace
    normalized = text.replace("\u00AD", "").replace("\u2011", "-")
    tokens = [t.lower() for t in _token_re.findall(normalized)]
    return tokens


def pdf_words_to_tokens(words: List[WordSpan]) -> List[Tuple[str, int]]:
    tokens: List[Tuple[str, int]] = []
    for idx, w in enumerate(words):
        for t in tokenize(w.text):
            tokens.append((t, idx))
    return tokens


def find_token_subsequence(
    haystack_tokens: List[Tuple[str, int]], needle_tokens: List[str]
) -> Optional[Tuple[int, int]]:
    """Return (start_word_index, end_word_index_inclusive) in words list for contiguous match.

    The indices returned refer to the WordSpan indices in the original page words list.
    """
    if not needle_tokens:
        return None
    # Build index from token to positions
    positions_by_token: Dict[str, List[int]] = {}
    for pos, (tok, _) in enumerate(haystack_tokens):
        positions_by_token.setdefault(tok, []).append(pos)

    first = needle_tokens[0]
    candidate_positions = positions_by_token.get(first, [])
    if not candidate_positions:
        return None

    for start_pos in candidate_positions:
        pos = start_pos
        matched = True
        for needle_tok in needle_tokens:
            if pos >= len(haystack_tokens) or haystack_tokens[pos][0] != needle_tok:
                matched = False
                break
            pos += 1
        if matched:
            # Map token positions back to word indices
            start_word_idx = haystack_tokens[start_pos][1]
            end_word_idx = haystack_tokens[pos - 1][1]
            return start_word_idx, end_word_idx

    return None


def union_rectangles(rectangles: List[Tuple[float, float, float, float]]) -> Optional[Tuple[float, float, float, float]]:
    if not rectangles:
        return None
    x0 = min(r[0] for r in rectangles)
    y0 = min(r[1] for r in rectangles)
    x1 = max(r[2] for r in rectangles)
    y1 = max(r[3] for r in rectangles)
    return (x0, y0, x1, y1)


class DocxBBoxMapper:
    def __init__(self, soffice_path: str = "soffice") -> None:
        self.soffice_path = soffice_path

    def map_file(self, docx_path: str) -> Dict[str, dict]:
        pdf_path = export_docx_to_pdf(docx_path, soffice_path=self.soffice_path)
        try:
            return self._map_with_pdf(docx_path, pdf_path)
        finally:
            try:
                os.remove(pdf_path)
            except Exception:
                pass

    def _map_with_pdf(self, docx_path: str, pdf_path: str) -> Dict[str, dict]:
        document = Document(docx_path)
        pages_words = get_pdf_words_by_page(pdf_path)

        mapping: Dict[str, dict] = {}

        # Pages
        pdf_doc = fitz.open(pdf_path)
        for page_index in range(len(pdf_doc)):
            page = pdf_doc[page_index]
            rect = page.rect
            mapping[f"page:{page_index+1}"] = {
                "page": page_index + 1,
                "bbox": [rect.x0, rect.y0, rect.x1, rect.y1],
                "spans": [[rect.x0, rect.y0, rect.x1, rect.y1]],
            }
        pdf_doc.close()

        # Build per-page token views once
        page_tokens: List[List[Tuple[str, int]]] = [pdf_words_to_tokens(words) for words in pages_words]

        # Helper to match text across pages in sequence
        def match_text_spans(text: str) -> Optional[Tuple[int, int, List[Tuple[float, float, float, float]]]]:
            tokens = tokenize(text)
            if not tokens:
                return None
            for p_idx, (words, tokens_in_page) in enumerate(zip(pages_words, page_tokens)):
                subseq = find_token_subsequence(tokens_in_page, tokens)
                if subseq is None:
                    continue
                start_w, end_w = subseq
                rects = [words[i].bbox for i in range(start_w, end_w + 1)]
                return p_idx, end_w - start_w + 1, rects
            return None

        # Paragraphs and Runs (body + tables)
        paragraph_counter = 0

        def process_paragraph(paragraph) -> None:
            nonlocal paragraph_counter
            para_id = f"para:{paragraph_counter}"
            paragraph_counter += 1

            paragraph_text = paragraph.text
            match = match_text_spans(paragraph_text)
            rects = match[2] if match else []
            mapping[para_id] = {
                "text": paragraph_text,
                "spans": [list(r) for r in rects],
                "bbox": list(union_rectangles(rects)) if rects else None,
            }

            # Runs
            for run_index, run in enumerate(paragraph.runs):
                run_text = run.text
                if not run_text:
                    mapping[f"run:{paragraph_counter-1}:{run_index}"] = {
                        "text": run_text,
                        "spans": [],
                        "bbox": None,
                    }
                    continue
                match_run = match_text_spans(run_text)
                run_rects = match_run[2] if match_run else []
                mapping[f"run:{paragraph_counter-1}:{run_index}"] = {
                    "text": run_text,
                    "spans": [list(r) for r in run_rects],
                    "bbox": list(union_rectangles(run_rects)) if run_rects else None,
                }

        # Body paragraphs
        for paragraph in document.paragraphs:
            process_paragraph(paragraph)

        # Tables and cells
        for table_index, table in enumerate(document.tables):
            for row_index, row in enumerate(table.rows):
                for col_index, cell in enumerate(row.cells):
                    cell_text = cell.text
                    match = match_text_spans(cell_text)
                    rects = match[2] if match else []
                    mapping[f"cell:{table_index}:{row_index}:{col_index}"] = {
                        "text": cell_text,
                        "spans": [list(r) for r in rects],
                        "bbox": list(union_rectangles(rects)) if rects else None,
                    }

                    # Paragraphs in cell
                    for paragraph in cell.paragraphs:
                        process_paragraph(paragraph)

        return mapping


def map_docx_to_bboxes(docx_path: str, soffice_path: str = "soffice") -> Dict[str, dict]:
    return DocxBBoxMapper(soffice_path=soffice_path).map_file(docx_path)


def mapping_to_json(mapping: Dict[str, dict]) -> str:
    return json.dumps(mapping, ensure_ascii=False, indent=2)

