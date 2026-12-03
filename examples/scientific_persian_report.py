# -*- coding: utf-8 -*-
"""
Example: Generating a bilingual Persian-English scientific report with tables,
technical tokens (RMSE, LSTM, ISO/IEC 17025, 500 Hz, 32-bit), and automated auditing.
"""

from pathlib import Path
from persian_docx_harness import (
    DataIntegrityGate,
    DeliveryPipeline,
    HarnessConfig,
    PersianDocxBuilder,
)


def main() -> None:
    out_dir = Path(__file__).resolve().parent / "output"
    out_docx = out_dir / "scientific_persian_report.docx"

    gate = DataIntegrityGate("Neural-Signal-Benchmark")
    gate.register_source("EXP-2026-01", "Laboratory Signal Acquisition Dataset (500 Hz)")
    gate.add_metric("sampling_rate", 500, "EXP-2026-01", unit="Hz")
    gate.add_metric("lstm_rmse", 0.042, "EXP-2026-01", unit="mV")

    config = HarnessConfig(
        default_signatory_name="دکتر نمونه",
        default_signatory_title="سرپرست آزمایشگاه پردازش سیگنال",
    )
    pipeline = DeliveryPipeline(str(out_docx), config=config)
    pipeline.set_data_gate(gate)

    def build_report(builder: PersianDocxBuilder) -> None:
        builder.add_standard_metadata_bar(
            date_str="1405/09/12",
            signatory="دکتر نمونه",
            doc_title="ارزیابی الگوریتم‌های یادگیری عمیق در پردازش سیگنال",
            doc_code="SCI-SIG-104",
        )
        builder.add_heading("۱. چکیده و هدف پژوهش", level=1)
        builder.add_paragraph(
            "در این مطالعه، عملکرد معماری‌های LSTM و CNN برای فیلترینگ نویز در سیگنال‌های زیستی با نرخ نمونه‌برداری 500 Hz "
            "و پردازنده 32-bit با فرکانس 168 MHz ارزیابی شده است. تمامی مراحل کالیبراسیون و آزمون مطابق الزامات استاندارد ISO/IEC 17025 انجام گردید.",
            bold_prefix="خلاصه علمی:",
        )
        builder.add_heading("۲. مقایسه کمی مدل‌ها", level=1)
        builder.add_spec_table(
            headers=["ردیف", "معماری مدل", "خطای RMSE و زمان پاسخ"],
            rows=[
                ["۱", "شبکه LSTM دوطرفه", "خطای RMSE برابر 0.042 mV و تاخیر 12 ms"],
                ["۲", "شبکه CNN تک‌بعدی", "خطای RMSE برابر 0.068 mV و تاخیر 6 ms"],
                ["۳", "فیلتر کلاسیک Kalman", "خطای RMSE برابر 0.115 mV و تاخیر 2 ms"],
            ],
            col_widths=[1.5, 5.0, 9.5],
        )
        builder.add_executive_signature()

    result = pipeline.run(build_report, required_metrics=["sampling_rate", "lstm_rmse"], export_pdf=True)
    print("Pipeline Result:", result)


if __name__ == "__main__":
    main()
