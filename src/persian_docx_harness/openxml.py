# -*- coding: utf-8 -*-
"""Cross-platform OpenXML BiDi, run-isolation, and table layout normalizer."""

import re
from typing import Optional
import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .config import HarnessConfig
from .sanitizer import PERSIAN_REGEX, TECH_PATTERN


DATE_RUN_PATTERN = re.compile(r"^[۰-۹0-9]{4}[/-][۰-۹0-9]{2}[/-][۰-۹0-9]{2}$")
HEADING_PATTERN = re.compile(r"^\s*(?:[۰-۹0-9]+\.\s+[\u0600-\u06FF]|فصل\s+|بخش\s+|پیوست\s+|مقدمه\s*)")
ACCIDENTAL_TEMPLATE_INDENTS = {"280", "274", "288", "270"}


def _ensure_settings_bidi(doc: docx.document.Document, config: HarnessConfig) -> None:
    """
    Ensures word/settings.xml defines <w:themeFontLang w:val='en-US' w:bidi='fa-IR'/>
    and compatibilityMode=15 (Word 2013+) so logical RTL alignments (w:jc='start') work reliably.
    """
    try:
        settings_el = doc.settings.element
        theme_lang = settings_el.find(qn("w:themeFontLang"))
        if theme_lang is None:
            theme_lang = OxmlElement("w:themeFontLang")
            settings_el.append(theme_lang)
        theme_lang.set(qn("w:val"), config.latin_locale)
        theme_lang.set(qn("w:bidi"), config.bidi_locale)

        compat = settings_el.find(qn("w:compat"))
        if compat is None:
            compat = OxmlElement("w:compat")
            settings_el.append(compat)
        compat_mode = None
        for cs in compat.findall(qn("w:compatSetting")):
            if cs.get(qn("w:name")) == "compatibilityMode":
                compat_mode = cs
                break
        if compat_mode is None:
            compat_mode = OxmlElement("w:compatSetting")
            compat_mode.set(qn("w:name"), "compatibilityMode")
            compat_mode.set(qn("w:uri"), "http://schemas.microsoft.com/office/word")
            compat.append(compat_mode)
        compat_mode.set(qn("w:val"), "15")
    except Exception:
        pass


def _ensure_sections_rtl(doc: docx.document.Document) -> None:
    """Ensures every <w:sectPr> has <w:bidi/> for native RTL section layout."""
    for section in doc.sections:
        sect_pr = section._sectPr
        if sect_pr.find(qn("w:bidi")) is None:
            sect_pr.append(OxmlElement("w:bidi"))


def _strip_bold_from_run(rPr) -> None:
    for tag in ("w:b", "w:bCs"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)


def _set_font_size(rPr, half_points: str) -> None:
    for sz_tag in ("w:sz", "w:szCs"):
        sz_el = rPr.find(qn(sz_tag))
        if sz_el is None:
            sz_el = OxmlElement(sz_tag)
            rPr.append(sz_el)
        sz_el.set(qn("w:val"), half_points)


def normalize_docx_openxml(docx_path: str, config: Optional[HarnessConfig] = None) -> None:
    """
    Cross-platform OpenXML Post-Flight Normalizer (requires zero COM / MS Word):
    1. Sets <w:themeFontLang w:bidi="fa-IR"/> in settings.xml and <w:bidi/> on sections.
    2. Guarantees <w:bidi/> and proper alignment on all Persian paragraphs.
    3. Guarantees <w:bidiVisual/>, <w:cantSplit/>, <w:tblHeader/>, and safe cell margins on tables.
    4. Reconstructs runs to isolate technical tokens (32-bit, 500 ms, ISO 6789)
       into pure LTR runs without <w:rtl/> and with w:cs="Calibri" + lang="en-US".
    5. Strips <w:rtl/> from Jalali date runs so dates render visually as YYYY/MM/DD.
    """
    cfg = config or HarnessConfig()
    latin_font = cfg.fonts.latin_font
    persian_font = cfg.fonts.persian_font
    allowed_fonts = set(cfg.fonts.allowed_persian_fonts)
    body_hp = str(int(cfg.fonts.body_size_pt * 2))
    heading_hp = str(int(cfg.fonts.heading_size_pt * 2))
    table_hp = str(int(cfg.fonts.table_size_pt * 2))

    doc = docx.Document(docx_path)
    _ensure_settings_bidi(doc, cfg)
    _ensure_sections_rtl(doc)

    def process_paragraph(p, is_table: bool = False, is_header: bool = False) -> None:
        full_text = p.text
        if not full_text:
            return

        pPr = p._p.get_or_add_pPr()
        if PERSIAN_REGEX.search(full_text):
            if pPr.find(qn("w:bidi")) is None:
                pPr.append(OxmlElement("w:bidi"))
            jc = pPr.find(qn("w:jc"))
            if jc is not None and jc.get(qn("w:val")) == "left":
                jc.set(qn("w:val"), "start")
            elif is_table and jc is not None and jc.get(qn("w:val")) == "right":
                jc.set(qn("w:val"), "start")
            clean_t = full_text.strip()
            if (
                not is_table
                and len(clean_t) > 100
                and not clean_t.startswith(("شکل", "نمودار", "جدول", cfg.default_formal_prefix))
            ):
                if jc is None:
                    jc = OxmlElement("w:jc")
                    pPr.append(jc)
                if jc.get(qn("w:val")) not in ("both", "distribute"):
                    jc.set(qn("w:val"), "both")

        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            if ind.get(qn("w:right")) in ACCIDENTAL_TEMPLATE_INDENTS:
                ind.attrib.pop(qn("w:right"), None)
            if ind.get(qn("w:left")) in ACCIDENTAL_TEMPLATE_INDENTS:
                ind.attrib.pop(qn("w:left"), None)
            if not ind.attrib:
                pPr.remove(ind)

        clean_text_check = full_text.strip()
        is_heading = False if is_table else bool(HEADING_PATTERN.match(clean_text_check) and len(clean_text_check) <= 80)

        if (
            not is_table
            and len(clean_text_check) > 80
            and not is_heading
            and not clean_text_check.startswith((cfg.default_formal_prefix, "شکل", "جدول", "نمودار"))
        ):
            runs = [r for r in p.runs if r.text.strip()]
            if runs and all(r.bold for r in runs):
                colon_pos = full_text.find(":")
                curr_pos = 0
                for r in p.runs:
                    r_len = len(r.text)
                    if not (colon_pos != -1 and colon_pos < 45 and (curr_pos + r_len) <= (colon_pos + 1)):
                        _strip_bold_from_run(r._r.get_or_add_rPr())
                    curr_pos += r_len

        if TECH_PATTERN.search(full_text):
            char_styles = []
            for r in p.runs:
                b = bool(r.bold)
                it = bool(r.italic)
                sz = None
                rPr = r._r.rPr
                if rPr is not None:
                    sz_elem = rPr.find(qn("w:sz"))
                    if sz_elem is None:
                        sz_elem = rPr.find(qn("w:szCs"))
                    if sz_elem is not None:
                        sz = sz_elem.get(qn("w:val"))
                for _ch in r.text:
                    char_styles.append((b, it, sz))

            segments = []
            last = 0
            for m in TECH_PATTERN.finditer(full_text):
                start, end = m.span()
                if start > last:
                    segments.append(("fa", full_text[last:start], last, start))
                segments.append(("tech", m.group(0), start, end))
                last = end
            if last < len(full_text):
                segments.append(("fa", full_text[last:], last, len(full_text)))

            # If a bold prefix before ':' falls inside an 'fa' segment of a long body paragraph, split at ':'
            colon_pos = full_text.find(":")
            if not is_table and not is_heading and len(clean_text_check) > 80 and 0 <= colon_pos < 45:
                split_segments = []
                split_at = colon_pos + 1
                for seg_kind, seg_text, s_idx, e_idx in segments:
                    if seg_kind == "fa" and s_idx < split_at < e_idx:
                        rel = split_at - s_idx
                        split_segments.append(("fa", seg_text[:rel], s_idx, split_at))
                        split_segments.append(("fa", seg_text[rel:], split_at, e_idx))
                    else:
                        split_segments.append((seg_kind, seg_text, s_idx, e_idx))
                segments = split_segments

            for r in list(p.runs):
                p._p.remove(r._r)

            for seg_kind, seg_text, start_idx, _end_idx in segments:
                is_bold = is_heading
                is_italic = False
                sz_val = heading_hp if is_heading else None
                if start_idx < len(char_styles) and not is_heading:
                    is_bold, is_italic, sz_val = char_styles[start_idx]
                    if is_table:
                        if not is_header:
                            is_bold = False
                    elif len(clean_text_check) > 80:
                        colon_pos = full_text.find(":")
                        if not (colon_pos != -1 and colon_pos < 45 and start_idx <= colon_pos):
                            is_bold = False
                if is_table and (not sz_val or sz_val == body_hp):
                    sz_val = table_hp

                new_r = OxmlElement("w:r")
                new_rPr = OxmlElement("w:rPr")

                if is_bold:
                    new_rPr.append(OxmlElement("w:b"))
                    new_rPr.append(OxmlElement("w:bCs"))
                if is_italic:
                    new_rPr.append(OxmlElement("w:i"))
                if sz_val:
                    _set_font_size(new_rPr, sz_val)

                rFonts = OxmlElement("w:rFonts")
                rFonts.set(qn("w:ascii"), latin_font)
                rFonts.set(qn("w:hAnsi"), latin_font)

                if seg_kind == "fa":
                    rFonts.set(qn("w:cs"), persian_font)
                    new_rPr.append(rFonts)
                    if not DATE_RUN_PATTERN.match(seg_text.strip()):
                        new_rPr.append(OxmlElement("w:rtl"))
                    lang = OxmlElement("w:lang")
                    lang.set(qn("w:bidi"), cfg.bidi_locale)
                    new_rPr.append(lang)
                else:
                    rFonts.set(qn("w:cs"), latin_font)
                    new_rPr.append(rFonts)
                    rtl_off = OxmlElement("w:rtl")
                    rtl_off.set(qn("w:val"), "0")
                    new_rPr.append(rtl_off)
                    lang = OxmlElement("w:lang")
                    lang.set(qn("w:val"), cfg.latin_locale)
                    new_rPr.append(lang)

                new_r.append(new_rPr)
                t_elem = OxmlElement("w:t")
                t_elem.text = seg_text
                if seg_text.startswith(" ") or seg_text.endswith(" "):
                    t_elem.set(qn("xml:space"), "preserve")
                new_r.append(t_elem)
                p._p.append(new_r)
        else:
            for r in p.runs:
                rPr = r._r.get_or_add_rPr()
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is None:
                    rFonts = OxmlElement("w:rFonts")
                    rPr.append(rFonts)
                rFonts.set(qn("w:ascii"), latin_font)
                rFonts.set(qn("w:hAnsi"), latin_font)
                rFonts.set(qn("w:cs"), persian_font)

                t_str = r.text.strip()
                if PERSIAN_REGEX.search(t_str) and not DATE_RUN_PATTERN.match(t_str):
                    if rPr.find(qn("w:rtl")) is None:
                        rPr.append(OxmlElement("w:rtl"))
                if PERSIAN_REGEX.search(t_str):
                    lang = rPr.find(qn("w:lang"))
                    if lang is None:
                        lang = OxmlElement("w:lang")
                        rPr.append(lang)
                    lang.set(qn("w:bidi"), cfg.bidi_locale)

                if is_heading:
                    if rPr.find(qn("w:b")) is None:
                        rPr.append(OxmlElement("w:b"))
                    if rPr.find(qn("w:bCs")) is None:
                        rPr.append(OxmlElement("w:bCs"))
                    _set_font_size(rPr, heading_hp)
                elif is_table:
                    if not is_header:
                        _strip_bold_from_run(rPr)
                    for sz_tag in ("w:sz", "w:szCs"):
                        sz_el = rPr.find(qn(sz_tag))
                        if sz_el is None or sz_el.get(qn("w:val")) == body_hp:
                            if sz_el is None:
                                sz_el = OxmlElement(sz_tag)
                                rPr.append(sz_el)
                            sz_el.set(qn("w:val"), table_hp)
                else:
                    if len(clean_text_check) > 80:
                        _strip_bold_from_run(rPr)
                    _set_font_size(rPr, body_hp)

    for p in doc.paragraphs:
        process_paragraph(p, is_table=False, is_header=False)

    for tbl in doc.tables:
        tblPr = tbl._tbl.tblPr
        if tblPr.find(qn("w:bidiVisual")) is None:
            tblPr.append(OxmlElement("w:bidiVisual"))
        jc = tblPr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            tblPr.append(jc)
        jc.set(qn("w:val"), "center")

        if len(tbl.rows) >= 3:
            first_trPr = tbl.rows[0]._tr.get_or_add_trPr()
            if first_trPr.find(qn("w:tblHeader")) is None:
                first_trPr.append(OxmlElement("w:tblHeader"))

        for row_idx, row in enumerate(tbl.rows):
            is_header_row = row_idx == 0
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            trHeight = trPr.find(qn("w:trHeight"))
            if trHeight is not None and trHeight.get(qn("w:hRule")) == "exact":
                trHeight.set(qn("w:hRule"), "atLeast")

            for cell in row.cells:
                tcPr = cell._tc.get_or_add_tcPr()
                tcMar = tcPr.find(qn("w:tcMar"))
                if tcMar is not None:
                    for side in ("w:top", "w:bottom"):
                        el = tcMar.find(qn(side))
                        if el is not None:
                            w_val = el.get(qn("w:w"))
                            if w_val and int(w_val) < 60:
                                el.set(qn("w:w"), "60")
                for p in cell.paragraphs:
                    process_paragraph(p, is_table=True, is_header=is_header_row)

    for rFonts in doc._element.xpath(".//w:rFonts"):
        cs = rFonts.get(qn("w:cs"))
        if cs and cs not in allowed_fonts:
            rFonts.set(qn("w:cs"), persian_font)

    for r in doc._element.xpath(".//w:r"):
        t_nodes = r.xpath(".//w:t")
        if t_nodes and t_nodes[0].text and DATE_RUN_PATTERN.match(t_nodes[0].text.strip()):
            for rtl in r.xpath(".//w:rPr/w:rtl"):
                rtl.getparent().remove(rtl)
            rPr = r.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:ascii"), persian_font)
            rFonts.set(qn("w:hAnsi"), persian_font)
            rFonts.set(qn("w:cs"), persian_font)

    doc.save(docx_path)
