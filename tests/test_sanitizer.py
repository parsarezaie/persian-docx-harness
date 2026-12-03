# -*- coding: utf-8 -*-
from persian_docx_harness.sanitizer import (
    TextSanitizer,
    format_jalali_date,
    normalize_persian_text,
    to_persian_digits,
)


def test_normalize_persian_text_arabic_chars_and_zwnj():
    raw = "كلمات عربي مي شود و كتاب ها در `my_var مي شود` است."
    out = normalize_persian_text(raw)
    assert out.startswith("کلمات عربی می\u200cشود و کتاب\u200cها در ")
    # Inline code must remain untouched
    assert "`my_var مي شود`" in out


def test_text_sanitizer_bullets_parens_and_slashes():
    raw = "• این یک تست (مدل LSTM) و استاندارد 9857 / 4723 در تاریخ 1405/08/23 است."
    clean = TextSanitizer.sanitize(raw)
    assert "•" not in clean
    assert "«مدل LSTM»" in clean
    assert "9857 و 4723" in clean
    # Date slash must be preserved
    assert "1405/08/23" in clean


def test_format_jalali_date_and_digits():
    assert to_persian_digits("2026-12-03") == "۲۰۲۶-۱۲-۰۳"
    assert format_jalali_date("1405/8/23") == "۱۴۰۵/۰۸/۲۳"
    assert format_jalali_date("23/08/1405") == "۱۴۰۵/۰۸/۲۳"
    assert format_jalali_date("۱۴۰۵-۰۸-۲۳") == "۱۴۰۵/۰۸/۲۳"
