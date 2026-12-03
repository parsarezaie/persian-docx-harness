# -*- coding: utf-8 -*-
"""Cross-platform pure python-docx builder for Persian-English technical documents."""

import os
import re
from pathlib import Path
from typing import Iterable, List, Optional, Sequence

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from .config import HarnessConfig
from .openxml import normalize_docx_openxml
from .sanitizer import TextSanitizer, format_jalali_date, to_persian_digits


class PersianDocxBuilder:
    """
    Cross-platform document builder built on pure python-docx + OpenXML.
    Requires zero Microsoft Word / Windows COM installation.
    Supports context-manager usage (`with PersianDocxBuilder() as builder:`).
    """

    @staticmethod
    def discover_template(start_dir: Optional[str] = None) -> Optional[str]:
        """Walks up to 5 directory levels to auto-discover a *template*.docx or *قالب*.docx file."""
        curr = Path(start_dir or os.getcwd()).resolve()
        for _ in range(5):
            for p in curr.glob("*.docx"):
                name_lower = p.name.lower()
                if ("template" in name_lower or "قالب" in name_lower) and not p.name.startswith("~$"):
                    return str(p)
            if curr.parent == curr:
                break
            curr = curr.parent
        return None

    def __init__(
        self,
        template_path: Optional[str] = None,
        auto_discover: bool = False,
        search_dir: Optional[str] = None,
        config: Optional[HarnessConfig] = None,
    ):
        self.config = config or HarnessConfig()
        self._has_metadata_bar = False

        resolved_template = None
        if template_path and os.path.exists(template_path):
            resolved_template = os.path.abspath(template_path)
        elif auto_discover:
            resolved_template = self.discover_template(search_dir)

        if resolved_template:
            self.doc = docx.Document(resolved_template)
            self.has_template = True
        else:
            self.doc = docx.Document()
            self._setup_document_rtl()
            self.has_template = False

    def __enter__(self) -> "PersianDocxBuilder":
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        return None

    def _setup_document_rtl(self) -> None:
        margin_cm = self.config.page_margin_cm
        for section in self.doc.sections:
            section.page_width = Cm(self.config.page_width_cm)
            section.page_height = Cm(self.config.page_height_cm)
            section.top_margin = Cm(margin_cm)
            section.bottom_margin = Cm(margin_cm)
            section.right_margin = Cm(margin_cm)
            section.left_margin = Cm(margin_cm)
            sect_pr = section._sectPr
            if sect_pr.find(qn("w:bidi")) is None:
                sect_pr.append(OxmlElement("w:bidi"))

        try:
            normal = self.doc.styles["Normal"]
            normal.font.name = self.config.fonts.latin_font
            normal.font.size = Pt(self.config.fonts.body_size_pt)
            rPr = normal.element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:ascii"), self.config.fonts.latin_font)
            rFonts.set(qn("w:hAnsi"), self.config.fonts.latin_font)
            rFonts.set(qn("w:cs"), self.config.fonts.persian_font)
            pPr = normal.element.get_or_add_pPr()
            if pPr.find(qn("w:bidi")) is None:
                pPr.append(OxmlElement("w:bidi"))
        except Exception:
            pass

    def _apply_run_style(
        self,
        run,
        size_pt: float,
        bold: bool = False,
        italic: bool = False,
        color_rgb: Optional[RGBColor] = None,
    ) -> None:
        run.bold = bold
        run.italic = italic
        run.font.name = self.config.fonts.latin_font
        run.font.size = Pt(size_pt)
        if color_rgb is not None:
            run.font.color.rgb = color_rgb

        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), self.config.fonts.latin_font)
        rFonts.set(qn("w:hAnsi"), self.config.fonts.latin_font)
        rFonts.set(qn("w:cs"), self.config.fonts.persian_font)

        hp = str(int(size_pt * 2))
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), hp)

        if bold and rPr.find(qn("w:bCs")) is None:
            rPr.append(OxmlElement("w:bCs"))

    def _set_paragraph_rtl(self, p, align: str = "right", space_before: float = 0, space_after: float = 6) -> None:
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("w:bidi")) is None:
            pPr.append(OxmlElement("w:bidi"))

        if align == "right":
            jc = pPr.find(qn("w:jc"))
            if jc is None:
                jc = OxmlElement("w:jc")
                pPr.append(jc)
            jc.set(qn("w:val"), "start")
        else:
            align_map = {
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }
            p.alignment = align_map.get(align, WD_ALIGN_PARAGRAPH.RIGHT)
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.right_indent = Pt(0)
        p.paragraph_format.left_indent = Pt(0)

    def add_title(self, text: str, subtitle: Optional[str] = None) -> None:
        """Adds centered document title and optional subtitle (skipped if metadata bar already holds title)."""
        if self._has_metadata_bar:
            return
        p = self.doc.add_paragraph()
        self._set_paragraph_rtl(p, align="center", space_before=12, space_after=6)
        r = p.add_run(TextSanitizer.sanitize(text))
        self._apply_run_style(r, size_pt=self.config.fonts.title_size_pt, bold=True)

        if subtitle:
            p_sub = self.doc.add_paragraph()
            self._set_paragraph_rtl(p_sub, align="center", space_before=0, space_after=18)
            r_sub = p_sub.add_run(TextSanitizer.sanitize(subtitle))
            self._apply_run_style(r_sub, size_pt=self.config.fonts.body_size_pt, italic=True)

    def add_heading(self, text: str, level: int = 1) -> None:
        """Adds structured Persian heading (12pt B Nazanin Bold by default)."""
        sb, sa = (14, 6) if level == 1 else ((10, 4) if level == 2 else (8, 4))
        p = self.doc.add_paragraph()
        self._set_paragraph_rtl(p, align="right", space_before=sb, space_after=sa)
        r = p.add_run(TextSanitizer.sanitize(text))
        self._apply_run_style(r, size_pt=self.config.fonts.heading_size_pt, bold=True)

    def add_paragraph(
        self,
        text: str,
        bold_prefix: Optional[str] = None,
        align: str = "justify",
        space_before: float = 0,
        space_after: float = 6,
    ) -> None:
        """Adds a sanitized body paragraph with optional bold prefix."""
        clean_text = TextSanitizer.sanitize(text)
        TextSanitizer.validate_prose(clean_text, self.config.audit.forbidden_prose_terms)

        p = self.doc.add_paragraph()
        self._set_paragraph_rtl(p, align=align, space_before=space_before, space_after=space_after)
        if bold_prefix:
            clean_prefix = TextSanitizer.sanitize(bold_prefix)
            r_pre = p.add_run(f"{clean_prefix} ")
            self._apply_run_style(r_pre, size_pt=self.config.fonts.body_size_pt, bold=True)
        r_body = p.add_run(clean_text)
        self._apply_run_style(r_body, size_pt=self.config.fonts.body_size_pt, bold=False)

    def add_structured_item(self, title: str, description: str) -> None:
        """Standalone bold header on its own line, followed by narrative body on next line."""
        clean_title = TextSanitizer.sanitize(title).rstrip(":") + ":"
        p_title = self.doc.add_paragraph()
        self._set_paragraph_rtl(p_title, align="right", space_before=6, space_after=2)
        r_title = p_title.add_run(clean_title)
        self._apply_run_style(r_title, size_pt=self.config.fonts.body_size_pt, bold=True)
        self.add_paragraph(description, align="justify", space_before=0, space_after=6)

    def add_bullet_item(self, text: str) -> None:
        """Adds a native Word bullet list item (never a manual Unicode bullet character)."""
        p = self.doc.add_paragraph(style="List Bullet")
        self._set_paragraph_rtl(p, align="justify", space_before=2, space_after=3)
        r = p.add_run(TextSanitizer.sanitize(text))
        self._apply_run_style(r, size_pt=self.config.fonts.body_size_pt, bold=False)

    def add_checklist_item(self, action: str) -> None:
        """Adds a native Word list item for operational checklists."""
        self.add_bullet_item(action)

    @staticmethod
    def _set_table_borders(table, color_hex: str = "000000", sz_eighths_pt: str = "4") -> None:
        tblPr = table._tbl.tblPr
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            f'<w:left w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            f'<w:bottom w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            f'<w:right w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            f'<w:insideH w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            f'<w:insideV w:val="single" w:sz="{sz_eighths_pt}" w:space="0" w:color="{color_hex}"/>'
            "</w:tblBorders>"
        )
        old = tblPr.find(qn("w:tblBorders"))
        if old is not None:
            tblPr.remove(old)
        tblPr.append(borders)

    @staticmethod
    def _set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 100, right: int = 100) -> None:
        tcPr = cell._tc.get_or_add_tcPr()
        old = tcPr.find(qn("w:tcMar"))
        if old is not None:
            tcPr.remove(old)
        tcMar = parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            f'<w:top w:w="{top}" w:type="dxa"/>'
            f'<w:left w:w="{left}" w:type="dxa"/>'
            f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
            f'<w:right w:w="{right}" w:type="dxa"/>'
            "</w:tcMar>"
        )
        tcPr.append(tcMar)

    @staticmethod
    def _set_cell_shading(cell, fill_hex: str) -> None:
        tcPr = cell._tc.get_or_add_tcPr()
        old = tcPr.find(qn("w:shd"))
        if old is not None:
            tcPr.remove(old)
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex.lstrip("#")}"/>')
        tcPr.append(shd)

    def add_table(
        self,
        num_rows: int,
        num_cols: int,
        headers: Optional[Sequence[str]] = None,
        col_widths: Optional[Sequence[float]] = None,
    ):
        """Creates an RTL-compliant centered table with clamped widths, cantSplit, and safe padding."""
        table = self.doc.add_table(rows=num_rows, cols=num_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False

        tblPr = table._tbl.tblPr
        if tblPr.find(qn("w:bidiVisual")) is None:
            tblPr.append(OxmlElement("w:bidiVisual"))
        self._set_table_borders(table, color_hex="000000", sz_eighths_pt="4")

        widths = list(col_widths) if col_widths and len(col_widths) == num_cols else None
        if widths:
            total_w = sum(widths)
            if total_w > self.config.max_table_width_cm:
                scale = self.config.max_table_width_cm / total_w
                widths = [w * scale for w in widths]

        for r_idx, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if r_idx == 0 and num_rows >= 3 and trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))

            for c_idx, cell in enumerate(row.cells):
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                self._set_cell_margins(cell)
                if widths:
                    cell.width = Cm(widths[c_idx])

        if headers:
            for c_idx, text in enumerate(headers):
                self.set_cell(
                    table,
                    1,
                    c_idx + 1,
                    str(text),
                    bold=True,
                    align="center",
                    font_size=self.config.fonts.table_size_pt,
                )

        # Spacer paragraph after table
        spacer = self.doc.add_paragraph()
        self._set_paragraph_rtl(spacer, align="right", space_before=0, space_after=4)
        return table

    def set_cell(
        self,
        table,
        row_idx: int,
        col_idx: int,
        text: str,
        bold: bool = False,
        align: str = "right",
        font_size: Optional[float] = None,
        color_rgb: Optional[RGBColor] = None,
    ) -> None:
        """Sets sanitized text in a 1-indexed table cell with RTL paragraph properties."""
        cell = table.cell(row_idx - 1, col_idx - 1)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.clear()
        self._set_paragraph_rtl(p, align=align, space_before=2, space_after=2)
        r = p.add_run(TextSanitizer.sanitize(text))
        self._apply_run_style(
            r,
            size_pt=font_size or self.config.fonts.table_size_pt,
            bold=bold,
            color_rgb=color_rgb,
        )

    def add_standard_metadata_bar(
        self,
        date_str: str,
        signatory: Optional[str] = None,
        doc_title: str = "",
        doc_code: str = "",
        strip_prefix_terms: Optional[Iterable[str]] = None,
        shading_hex: Optional[str] = None,
    ):
        """
        Adds a standard 7-cell RTL metadata bar (9pt regular, non-bold, 16.00 cm total width):
        [تاریخ تنظیم: | ۱۴۰۵/۰۸/۲۳ | تنظیم‌کننده: | Author | عنوان: | Title | Code]
        """
        self._has_metadata_bar = True
        fa_date = format_jalali_date(date_str)
        clean_code = str(doc_code).replace("کد سند:", "").replace("کد سند", "").strip()
        clean_title = str(doc_title).strip()
        for term in strip_prefix_terms or ():
            clean_title = re.sub(rf"[\(«]?{re.escape(term)}[\)»]?", "", clean_title)
        clean_title = re.sub(r"\s{2,}", " ", clean_title).strip()

        resolved_signatory = signatory if signatory is not None else self.config.default_signatory_name
        # Sum = 16.00 cm to match A4 printable width (21.0 - 2*2.5 cm)
        col_widths = [1.6, 1.9, 1.9, 2.2, 1.5, 4.5, 2.4]
        tbl = self.add_table(num_rows=1, num_cols=7, col_widths=col_widths)

        cells_data = [
            "تاریخ تنظیم:",
            fa_date,
            "تنظیم‌کننده:",
            resolved_signatory,
            "عنوان:",
            clean_title,
            clean_code,
        ]
        for c_idx, text in enumerate(cells_data, start=1):
            cell = tbl.cell(0, c_idx - 1)
            if shading_hex:
                self._set_cell_shading(cell, shading_hex)
            self.set_cell(
                tbl,
                1,
                c_idx,
                text,
                bold=False,
                align="center",
                font_size=self.config.fonts.metadata_size_pt,
            )
        return tbl

    def add_spec_table(
        self,
        headers: Sequence[str],
        rows: Sequence[Sequence[object]],
        col_widths: Optional[Sequence[float]] = None,
        alignments: Optional[Sequence[str]] = None,
    ):
        """Creates a high-density technical specification table."""
        tbl = self.add_table(
            num_rows=len(rows) + 1,
            num_cols=len(headers),
            headers=headers,
            col_widths=col_widths,
        )
        for r_idx, row_data in enumerate(rows, start=2):
            for c_idx, val in enumerate(row_data, start=1):
                col_align = (
                    alignments[c_idx - 1]
                    if alignments and len(alignments) >= c_idx
                    else ("center" if c_idx == 1 else "right")
                )
                self.set_cell(
                    tbl,
                    r_idx,
                    c_idx,
                    str(val),
                    bold=False,
                    align=col_align,
                    font_size=self.config.fonts.table_size_pt,
                )
        return tbl

    def add_callout_box(
        self,
        title: str,
        prompt_en: Optional[str] = None,
        body_fa: Optional[str] = None,
        border_hex: str = "E53E3E",
        bg_hex: str = "FFF5F5",
    ):
        """Adds a bordered image-placeholder / prompt callout box."""
        num_rows = 1 + int(bool(body_fa)) + int(bool(prompt_en))
        tbl = self.add_table(num_rows=num_rows, num_cols=1, col_widths=[16.0])
        tblPr = tbl._tbl.tblPr
        old_borders = tblPr.find(qn("w:tblBorders"))
        if old_borders is not None:
            tblPr.remove(old_borders)
        tblPr.append(
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                f'<w:top w:val="single" w:sz="12" w:space="0" w:color="{border_hex.lstrip("#")}"/>'
                f'<w:left w:val="single" w:sz="12" w:space="0" w:color="{border_hex.lstrip("#")}"/>'
                f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="{border_hex.lstrip("#")}"/>'
                f'<w:right w:val="single" w:sz="12" w:space="0" w:color="{border_hex.lstrip("#")}"/>'
                '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                "</w:tblBorders>"
            )
        )
        for row in tbl.rows:
            self._set_cell_shading(row.cells[0], bg_hex)

        current_row = 1
        self.set_cell(
            tbl,
            current_row,
            1,
            f"[محل درج تصویر: {title}]",
            bold=True,
            align="right",
            color_rgb=RGBColor(0xC8, 0x00, 0x00),
        )
        if body_fa:
            current_row += 1
            self.set_cell(tbl, current_row, 1, body_fa, bold=False, align="justify")
        if prompt_en:
            current_row += 1
            cell_p = tbl.cell(current_row - 1, 0)
            p = cell_p.paragraphs[0]
            p.clear()
            self._set_paragraph_rtl(p, align="right", space_before=2, space_after=2)
            r = p.add_run(f"دستور پیشنهادی (Prompt) جهت تولید با هوش مصنوعی:\n{prompt_en.strip()}")
            self._apply_run_style(r, size_pt=9.5, italic=True)
        return tbl

    def add_executive_signature(
        self,
        signatory_name: Optional[str] = None,
        signatory_title: Optional[str] = None,
        formal_prefix: Optional[str] = None,
    ) -> None:
        """Adds a clean executive signature block."""
        name = signatory_name if signatory_name is not None else self.config.default_signatory_name
        title = signatory_title if signatory_title is not None else self.config.default_signatory_title
        prefix = formal_prefix if formal_prefix is not None else self.config.default_formal_prefix

        lines = [line for line in (prefix, name, title) if line]
        for idx, line in enumerate(lines):
            p = self.doc.add_paragraph()
            self._set_paragraph_rtl(
                p,
                align="right",
                space_before=18 if idx == 0 else 0,
                space_after=4 if idx == len(lines) - 1 else 2,
            )
            r = p.add_run(line)
            self._apply_run_style(r, size_pt=self.config.fonts.body_size_pt, bold=False)

    def add_page_break(self) -> None:
        """Inserts a clean page break."""
        self.doc.add_page_break()

    @staticmethod
    def to_persian_digits(text: str) -> str:
        return to_persian_digits(text)

    @staticmethod
    def format_jalali_date(date_input: str) -> str:
        return format_jalali_date(date_input)

    def save(self, output_path: str, normalize: bool = True, audit: bool = False) -> bool:
        """Saves the .docx file, runs OpenXML BiDi/token normalization, and optionally audits it."""
        abs_path = os.path.abspath(output_path)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        self.doc.save(abs_path)

        if normalize:
            normalize_docx_openxml(abs_path, config=self.config)

        if audit:
            from .auditor import print_audit_report

            return print_audit_report(abs_path, config=self.config.audit)
        return True
