# -*- coding: utf-8 -*-
import docx
from docx.oxml.ns import qn

from persian_docx_harness.openxml import normalize_docx_openxml


def test_normalize_docx_openxml_sets_bidi_settings_and_isolates_tokens(tmp_path):
    doc_path = tmp_path / "raw_mixed.docx"
    doc = docx.Document()
    doc.add_paragraph(
        "سیستم مبتنی بر پردازنده 32-bit با فرکانس 168 MHz طبق استاندارد ISO/IEC 17025 عمل می‌کند."
    )
    doc.add_paragraph("۱۴۰۵/۰۸/۲۳")
    tbl = doc.add_table(rows=3, cols=2)
    tbl.cell(0, 0).text = "ردیف"
    tbl.cell(0, 1).text = "توضیحات"
    tbl.cell(1, 0).text = "۱"
    tbl.cell(1, 1).text = "دقت سنسور 250 kg"
    tbl.cell(2, 0).text = "۲"
    tbl.cell(2, 1).text = "زمان پاسخ 500 ms"
    doc.save(str(doc_path))

    normalize_docx_openxml(str(doc_path))

    normalized = docx.Document(str(doc_path))

    # 1. settings.xml must contain themeFontLang w:bidi="fa-IR"
    theme_lang = normalized.settings.element.find(qn("w:themeFontLang"))
    assert theme_lang is not None
    assert theme_lang.get(qn("w:bidi")) == "fa-IR"

    # 2. Section must have <w:bidi/>
    assert normalized.sections[0]._sectPr.find(qn("w:bidi")) is not None

    # 3. First paragraph must have <w:bidi/> and isolated LTR runs for technical tokens
    p0 = normalized.paragraphs[0]
    assert p0._p.pPr.find(qn("w:bidi")) is not None
    tech_runs = [r for r in p0.runs if r.text in ("32-bit", "168 MHz", "ISO/IEC 17025")]
    assert len(tech_runs) == 3
    for tr in tech_runs:
        rPr = tr._r.rPr
        rtl_el = rPr.find(qn("w:rtl"))
        assert rtl_el is None or rtl_el.get(qn("w:val")) == "0"
        assert rPr.find(qn("w:rFonts")).get(qn("w:cs")) == "Calibri"
        assert rPr.find(qn("w:lang")).get(qn("w:val")) == "en-US"

    # 4. Date run must NOT have <w:rtl/>
    p_date = normalized.paragraphs[1]
    for r in p_date.runs:
        assert r._r.rPr.find(qn("w:rtl")) is None

    # 5. Table must have <w:bidiVisual/>, <w:tblHeader/>, and <w:cantSplit/>
    t0 = normalized.tables[0]
    assert t0._tbl.tblPr.find(qn("w:bidiVisual")) is not None
    assert t0.rows[0]._tr.trPr.find(qn("w:tblHeader")) is not None
    for row in t0.rows:
        assert row._tr.trPr.find(qn("w:cantSplit")) is not None
