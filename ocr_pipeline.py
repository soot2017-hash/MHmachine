# ocr_pipeline.py
"""Offline OCR pipeline for scanned laboratory PDF pages.

Pipeline stages:
1. Render each PDF page to a high-resolution image (pypdfium2).
2. Preprocess the image (grayscale, autocontrast, sharpen).
3. Dual-engine OCR (PaddleOCR + Tesseract) with graceful degradation.
4. Return per-page (page_number, text, method, is_ocr) tuples compatible
   with the extraction parsers in indigo_lab_machine.py.
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional

RENDER_SCALE = 3.0
MIN_TEXT_LENGTH = 15


def _render_page(pdf_path: Path, page_number: int) -> Optional[object]:
    try:
        import pypdfium2 as pdfium  # type: ignore

        doc = pdfium.PdfDocument(str(pdf_path))
        if not (1 <= page_number <= len(doc)):
            return None
        return doc[page_number - 1].render(scale=RENDER_SCALE).to_pil()
    except Exception:
        return None


def _preprocess(pil_img):
    from PIL import ImageFilter, ImageOps

    img = pil_img.convert("L")
    img = ImageOps.autocontrast(img)
    img = img.filter(ImageFilter.SHARPEN)
    return img


def _ocr_paddle(img) -> str:
    try:
        import numpy as np  # type: ignore
        from paddleocr import PaddleOCR  # type: ignore

        engine = PaddleOCR(use_angle_cls=True, lang="en", show_log=False)
        res = engine.ocr(np.array(img), cls=True)
        lines: list[str] = []
        for block in res or []:
            for item in block or []:
                if item and len(item) >= 2:
                    lines.append(str(item[1][0]))
        return "\n".join(lines)
    except Exception:
        return ""


def _ocr_tesseract(img) -> str:
    try:
        import pytesseract  # type: ignore

        return pytesseract.image_to_string(img, lang="eng") or ""
    except Exception:
        return ""


def _choose_best(primary: str, secondary: str) -> tuple[str, str]:
    primary = (primary or "").strip()
    secondary = (secondary or "").strip()
    if primary and secondary:
        return (primary if len(primary) >= len(secondary) else secondary), "ocr_dual_pass"
    if primary or secondary:
        return (primary or secondary), "ocr_single_pass"
    return "", "scan_unreadable"


def run_ocr_pipeline(pdf_path: Path) -> list[tuple[int, str, str, bool]]:
    pages: list[tuple[int, str, str, bool]] = []
    try:
        import pypdfium2 as pdfium  # type: ignore

        page_count = len(pdfium.PdfDocument(str(pdf_path)))
    except Exception:
        return [(1, "", "pdf_error", True)]

    for pno in range(1, page_count + 1):
        img = _render_page(pdf_path, pno)
        if img is None:
            pages.append((pno, "", "scan_unreadable", True))
            continue

        processed = _preprocess(img)
        text, method = _choose_best(_ocr_paddle(processed), _ocr_tesseract(processed))

        if len(text) < MIN_TEXT_LENGTH:
            pages.append((pno, "", "scan_unreadable", True))
        else:
            pages.append((pno, text, method, True))

    return pages
