# -*- coding: utf-8 -*-
"""Abstract PDF export backend interface and LibreOffice fallback."""

import shutil
import subprocess
from pathlib import Path
from typing import Protocol


class PdfExporter(Protocol):
    """Protocol for optional DOCX-to-PDF exporters."""

    def export_pdf(self, docx_path: str, pdf_path: str) -> bool:
        """Converts a normalized .docx file into .pdf. Returns True on success."""
        ...


class LibreOfficePdfExporter:
    """Cross-platform PDF exporter using headless LibreOffice (`soffice`), if installed."""

    @staticmethod
    def is_available() -> bool:
        return shutil.which("soffice") is not None or shutil.which("libreoffice") is not None

    def export_pdf(self, docx_path: str, pdf_path: str) -> bool:
        binary = shutil.which("soffice") or shutil.which("libreoffice")
        if not binary:
            return False
        docx_file = Path(docx_path).resolve()
        pdf_file = Path(pdf_path).resolve()
        out_dir = pdf_file.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        result = subprocess.run(
            [binary, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_file)],
            capture_output=True,
            text=True,
            check=False,
        )
        generated = out_dir / f"{docx_file.stem}.pdf"
        if result.returncode == 0 and generated.exists():
            if generated != pdf_file:
                generated.replace(pdf_file)
            return True
        return False
