---
name: persian-docx-harness
description: Generate, normalize, and audit zero-defect Persian-English technical Word (.docx) and PDF documents with deterministic OpenXML BiDi handling, LTR technical token isolation, Jalali date protection, and automated XML/PDF layout auditing.
---

# Persian DOCX Harness (`persian-docx-harness`)

Use this skill whenever generating, editing, or auditing Persian (Farsi) or bilingual Persian-English Microsoft Word (`.docx`) documents.

## Core Problems Solved
1. **BiDi & RTL XML Enforcement (`<w:bidi/>`, `<w:bidiVisual/>`, `w:themeFontLang`)**: Standard `python-docx` creates LTR paragraphs and reversed LTR tables. This harness enforces RTL at `settings.xml`, `sectPr`, `pPr`, and `tblPr` levels across Linux, macOS, and Windows without requiring Microsoft Word COM.
2. **Technical Token LTR Isolation**: Prevents numbers, units, and standard codes (`500 Hz`, `32-bit`, `168 MHz`, `ISO/IEC 17025`, `250 kg`) from inverting inside RTL Persian prose by isolating them into dedicated LTR runs (`<w:rtl w:val="0"/>`, `w:cs="Calibri"`, `w:lang="en-US"`).
3. **Jalali Date Orientation**: Normalizes Jalali dates to Persian digits (`۱۴۰۵/۰۹/۱۲`) in non-RTL runs so they render visually as Year-on-Left, Day-on-Right.
4. **Typography & Punctuation Hygiene**: Normalizes Arabic Yeh/Kaf (`ي`/`ك`) to Persian (`ی`/`ک`), enforces ZWNJ (`U+200C`), strips manual Unicode bullets, converts mixed Persian-Latin parentheses to `«...»`, and replaces raw number slashes with `و`.
5. **Pre-Flight XML & PDF Layout Auditing**: Automatically rejects documents with missing `<w:bidi/>`, missing `<w:cantSplit/>` / `<w:tblHeader/>`, orphan headings, accidental blank trailing pages, text overlap, or margin overflow.
6. **Zero-Hallucination Data Gate (`DataIntegrityGate`)**: Ensures every key technical metric cites a registered source before document synthesis begins.

## Quick Workflow

```python
from persian_docx_harness import (
    DataIntegrityGate,
    DeliveryPipeline,
    HarnessConfig,
    PersianDocxBuilder,
)

gate = DataIntegrityGate("ThermalLab")
gate.register_source("ISO-17025", "Calibration Certificate #402")
gate.add_metric("uncertainty", 0.02, "ISO-17025", unit="%")

pipeline = DeliveryPipeline("output/report.docx", config=HarnessConfig())
pipeline.set_data_gate(gate)

def build(builder: PersianDocxBuilder) -> None:
    builder.add_standard_metadata_bar(
        date_str="1405/09/12",
        signatory="Author Name",
        doc_title="گزارش فنی کالیبراسیون",
        doc_code="LAB-CAL-01",
    )
    builder.add_heading("۱. نتایج آزمون", level=1)
    builder.add_paragraph(
        "عدم قطعیت اندازه‌گیری برابر 0.02% با نرخ نمونه‌برداری 500 Hz ثبت شد.",
        bold_prefix="خلاصه اجرایی:",
    )
    builder.add_spec_table(
        headers=["ردیف", "پارامتر", "مقدار"],
        rows=[["۱", "نرخ نمونه‌برداری", "500 Hz"], ["۲", "عدم قطعیت", "0.02%"]],
        col_widths=[1.5, 5.0, 9.5],
    )

result = pipeline.run(build, required_metrics=["uncertainty"], export_pdf=True)
assert result["status"] == "PASS"
```

## CLI Audit Command
```bash
persian-docx-audit path/to/document.docx
```
