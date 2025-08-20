from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, List, Tuple, Iterable, Optional

import fitz  # PyMuPDF


@dataclass
class WordBox:
    page_number: int
    word_index: int
    text: str
    bbox: Tuple[float, float, float, float]


def normalize_text(s: str) -> str:
    if s is None:
        return ""
    # Replace smart quotes / dashes with ASCII to improve matching stability
    s = (
        s.replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u02BC", "'")
        .replace("\u201C", '"')
        .replace("\u201D", '"')
        .replace("\u2013", "-")
        .replace("\u2014", "-")
        .replace("\u00AD", "")  # soft hyphen
        .replace("\u200B", "")  # zero width space
    )
    s = re.sub(r"\s+", " ", s, flags=re.MULTILINE)
    return s.strip()


def load_pdf_words(pdf_path: str) -> Tuple[Dict[int, List[WordBox]], Dict[int, Tuple[float, float, float, float]]]:
    doc = fitz.open(pdf_path)
    words_by_page: Dict[int, List[WordBox]] = {}
    page_rects: Dict[int, Tuple[float, float, float, float]] = {}

    for page_index in range(doc.page_count):
        page = doc[page_index]
        page_number = page_index + 1
        page_rects[page_number] = tuple(page.rect)
        words_raw = page.get_text("words")  # x0, y0, x1, y1, word, block_no, line_no, word_no
        # Sort by reading order
        words_raw.sort(key=lambda w: (w[5], w[6], w[7]))
        words: List[WordBox] = []
        for idx, w in enumerate(words_raw):
            x0, y0, x1, y1, txt, _b, _l, _w = w
            if not txt:
                continue
            words.append(
                WordBox(page_number=page_number, word_index=idx, text=normalize_text(txt), bbox=(x0, y0, x1, y1))
            )
        words_by_page[page_number] = words
    doc.close()
    return words_by_page, page_rects


def _find_token_sequence(
    haystack_tokens: List[str], needle_tokens: List[str], start_index: int
) -> Optional[Tuple[int, int]]:
    """Return (start, end_inclusive) indices if found, else None."""
    if not needle_tokens:
        return None
    # Simple sliding window exact match on normalized tokens
    n = len(haystack_tokens)
    m = len(needle_tokens)
    if m > n:
        return None
    # Start from start_index
    for i in range(start_index, n - m + 1):
        if haystack_tokens[i : i + m] == needle_tokens:
            return i, i + m - 1
    return None


def _union_bbox(boxes: Iterable[Tuple[float, float, float, float]]) -> Optional[Tuple[float, float, float, float]]:
    boxes = list(boxes)
    if not boxes:
        return None
    x0 = min(b[0] for b in boxes)
    y0 = min(b[1] for b in boxes)
    x1 = max(b[2] for b in boxes)
    y1 = max(b[3] for b in boxes)
    return (x0, y0, x1, y1)


def find_text_segments_across_pages(
    words_by_page: Dict[int, List[WordBox]],
    text: str,
    start_from_page: int = 1,
    start_from_word_index: int = 0,
) -> Tuple[List[Dict], int, int]:
    """Greedy-find the normalized text across pages as a sequence of page segments.

    Returns (segments, last_page, last_word_idx_after) where segments is a list of dicts:
      {"page_number": int, "start_word": int, "end_word": int, "bbox": (x0,y0,x1,y1)}
    """
    target = normalize_text(text)
    if not target:
        return [], start_from_page, start_from_word_index
    needle_tokens = target.split(" ")

    segments: List[Dict] = []
    current_page = start_from_page
    current_word_index = start_from_word_index

    while needle_tokens and current_page in words_by_page:
        words = words_by_page[current_page]
        haystack_tokens = [w.text for w in words]
        match = _find_token_sequence(haystack_tokens, needle_tokens, current_word_index)
        if match is None:
            # Move to next page
            current_page += 1
            current_word_index = 0
            continue
        start_i, end_i = match
        boxes = [words[i].bbox for i in range(start_i, end_i + 1)]
        bbox = _union_bbox(boxes)
        segments.append(
            {
                "page_number": current_page,
                "start_word": start_i,
                "end_word": end_i,
                "bbox": bbox,
            }
        )
        # Advance needle and cursor
        consumed = end_i - start_i + 1
        needle_tokens = needle_tokens[consumed:]
        current_word_index = end_i + 1
        if current_word_index >= len(words):
            current_page += 1
            current_word_index = 0

    return segments, current_page, current_word_index


def approximate_boxes_for_text(
    words_by_page: Dict[int, List[WordBox]],
    text: str,
    start_from_page: int = 1,
    start_from_word_index: int = 0,
) -> Tuple[List[Dict], int, int]:
    """Fallback: union of boxes for individually matched tokens (>=3 chars) in order."""
    target = normalize_text(text)
    tokens = [t for t in target.split(" ") if len(t) >= 3]
    if not tokens:
        return [], start_from_page, start_from_word_index

    segments: List[Dict] = []
    current_page = start_from_page
    current_word_index = start_from_word_index
    for token in tokens:
        page = current_page
        word_idx = current_word_index
        found = False
        while page in words_by_page:
            words = words_by_page[page]
            for i in range(word_idx, len(words)):
                if words[i].text == token:
                    segments.append(
                        {
                            "page_number": page,
                            "start_word": i,
                            "end_word": i,
                            "bbox": words[i].bbox,
                        }
                    )
                    current_page = page
                    current_word_index = i + 1
                    if current_word_index >= len(words):
                        current_page += 1
                        current_word_index = 0
                    found = True
                    break
            if found:
                break
            page += 1
            word_idx = 0
    return segments, current_page, current_word_index

