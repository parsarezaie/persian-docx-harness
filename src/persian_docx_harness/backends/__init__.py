# -*- coding: utf-8 -*-
"""Optional PDF export backends (Windows Word COM and LibreOffice headless)."""

from typing import Optional

from .base import LibreOfficePdfExporter, PdfExporter
from .word_com import WordComPdfExporter


def get_default_pdf_exporter() -> Optional[PdfExporter]:
    """Returns the best available PDF exporter on the current platform, or None."""
    if WordComPdfExporter.is_available():
        return WordComPdfExporter()
    if LibreOfficePdfExporter.is_available():
        return LibreOfficePdfExporter()
    return None


__all__ = [
    "PdfExporter",
    "LibreOfficePdfExporter",
    "WordComPdfExporter",
    "get_default_pdf_exporter",
]
