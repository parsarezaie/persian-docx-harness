# -*- coding: utf-8 -*-
import docx

from persian_docx_harness.auditor import audit_docx_text_and_xml


def test_auditor_catches_bidi_and_typography_defects(tmp_path):
    bad_docx = tmp_path / "bad.docx"
    doc = docx.Document()
    doc.add_paragraph("• پاراگراف دارای بولت دستی و پرانتز ترکیبی (تست Test) و تاریخ 1405/08/23")
    doc.add_table(rows=3, cols=2)
    doc.save(str(bad_docx))

    issues = audit_docx_text_and_xml(str(bad_docx), forbidden_terms=["ForbiddenVendor"])
    issue_types = {iss["type"] for iss in issues}

    assert "MANUAL_BULLET" in issue_types
    assert "MIXED_PARENTHESIS" in issue_types
    assert "ENGLISH_DATE_DEFECT" in issue_types
    assert "PARAGRAPH_NO_BIDI" in issue_types
    assert "TABLE_NOT_RTL" in issue_types
    assert "TABLE_NO_HEADER_REPEAT" in issue_types
    assert "TABLE_ROW_NO_CANTSPLIT" in issue_types
