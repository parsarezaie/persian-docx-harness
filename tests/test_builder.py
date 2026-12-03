# -*- coding: utf-8 -*-
from persian_docx_harness.auditor import audit_docx_text_and_xml
from persian_docx_harness.builder import PersianDocxBuilder
from persian_docx_harness.config import HarnessConfig


def test_builder_creates_audit_clean_scientific_docx(tmp_path):
    out_docx = tmp_path / "scientific_sample.docx"
    cfg = HarnessConfig(default_signatory_name="دکتر آزمایشی", default_signatory_title="پژوهشگر ارشد")

    with PersianDocxBuilder(config=cfg) as builder:
        builder.add_standard_metadata_bar(
            date_str="1405/08/23",
            signatory="پژوهشگر نمونه",
            doc_title="گزارش علمی ارزیابی مدل‌های یادگیری عمیق",
            doc_code="SCI-ML-01",
        )
        builder.add_heading("۱. مقدمه و مبانی نظری", level=1)
        builder.add_paragraph(
            "در این پژوهش، عملکرد شبکه LSTM در پیش‌بینی سری‌های زمانی با نرخ نمونه‌برداری 500 Hz و خطای RMSE بررسی شده است. "
            "نتایج نشان می‌دهد که استفاده از پردازنده 32-bit با فرکانس 168 MHz زمان استنتاج را به 12 ms کاهش می‌دهد و با استاندارد ISO/IEC 17025 همخوانی دارد.",
            bold_prefix="خلاصه اجرایی:",
        )
        builder.add_bullet_item("کاهش خطای پیش‌بینی تا 0.02% در داده‌های آزمون.")
        builder.add_spec_table(
            headers=["ردیف", "مدل / الگوریتم", "شاخص دقت و زمان اجرا"],
            rows=[
                ["۱", "شبکه LSTM", "خطای RMSE برابر 0.04 و زمان پاسخ 12 ms"],
                ["۲", "مدل CNN", "خطای RMSE برابر 0.06 و مصرف حافظه 64 MB"],
                ["۳", "مدل پایه", "خطای RMSE برابر 0.11 و زمان پاسخ 5 ms"],
            ],
            col_widths=[1.5, 4.5, 10.0],
        )
        builder.add_executive_signature()
        passed = builder.save(str(out_docx), normalize=True, audit=True)

    assert passed is True
    assert audit_docx_text_and_xml(str(out_docx)) == []
