# -*- coding: utf-8 -*-
"""Optional Windows Microsoft Word COM backend (requires pywin32 + MS Word)."""

import gc
import os
import sys
from pathlib import Path


class WordComPdfExporter:
    """Exports normalized .docx files to PDF using Microsoft Word COM automation on Windows."""

    @staticmethod
    def is_available() -> bool:
        if sys.platform != "win32":
            return False
        try:
            import win32com.client  # noqa: F401
            return True
        except ImportError:
            return False

    def export_pdf(self, docx_path: str, pdf_path: str) -> bool:
        if not self.is_available():
            return False
        import win32com.client

        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)
        Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)

        word = None
        doc = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(abs_docx)
            doc.SaveAs2(abs_pdf, FileFormat=17)  # wdFormatPDF = 17
            return os.path.exists(abs_pdf)
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            gc.collect()
            try:
                import pythoncom

                pythoncom.CoFreeUnusedLibraries()
            except Exception:
                pass
