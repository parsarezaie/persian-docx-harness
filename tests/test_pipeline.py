# -*- coding: utf-8 -*-
from persian_docx_harness.builder import PersianDocxBuilder
from persian_docx_harness.gatekeeper import DataIntegrityGate
from persian_docx_harness.pipeline import DeliveryPipeline


def test_delivery_pipeline_end_to_end(tmp_path):
    out_docx = tmp_path / "pipeline_report.docx"
    pipeline = DeliveryPipeline(str(out_docx))

    gate = DataIntegrityGate("SciBenchmark")
    gate.register_source("LAB-LOG-01", "Oscilloscope & DAQ Log")
    gate.add_metric("sampling_rate", 500, "LAB-LOG-01", unit="Hz")
    pipeline.set_data_gate(gate)

    def build(builder: PersianDocxBuilder):
        builder.add_title("گزارش آزمایشی پایپ‌لاین", "تست یکپارچه بدون خطا")
        builder.add_heading("۱. نتایج اندازه‌گیری", level=1)
        builder.add_paragraph(
            "نرخ نمونه‌برداری سیستم 500 Hz ثبت شد و داده‌ها در فرمت دیجیتال ذخیره گردید.",
            bold_prefix="مشخصه سیستم:",
        )

    result = pipeline.run(build, required_metrics=["sampling_rate"], export_pdf=False)
    assert result["status"] == "PASS"
    assert out_docx.exists()
    assert (tmp_path / "pipeline_report_data_manifest.json").exists()
