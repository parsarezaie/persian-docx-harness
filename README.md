# persian-docx-harness

[![CI](https://github.com/parsarezaie/persian-docx-harness/actions/workflows/ci.yml/badge.svg)](https://github.com/parsarezaie/persian-docx-harness/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)

Cross-platform OpenXML BiDi engine, Persian typography sanitizer, pre-flight XML/PDF layout auditor, and zero-hallucination data gate for bilingual Persian-English Word (`.docx`) documents.

<div dir="rtl">

**persian-docx-harness** یک پکیج استاندارد و کراس‌پلتفرم پایتون (بدون نیاز به Word COM در هسته اصلی) برای تولید، نرمال‌سازی OpenXML و ممیزی خودکار اسناد فنی و علمی فارسی-انگلیسی در فرمت `.docx` و `.pdf` است.

</div>

---

## Sample Output

![Sample Persian-English Technical Report](docs/assets/sample_report.png)

---

## Why `persian-docx-harness`?

Standard `python-docx` and even RTL forks leave critical gaps when generating production Persian-English engineering or scientific documents:

| Problem in Raw `python-docx` | How `persian-docx-harness` Fixes It |
| :--- | :--- |
| **LTR Paragraphs & Reversed Tables** | Injects `<w:themeFontLang w:bidi="fa-IR"/>` in `settings.xml`, `<w:bidi/>` on sections & paragraphs, and `<w:bidiVisual/>` + `<w:cantSplit/>` + `<w:tblHeader/>` on tables. |
| **Inverted Technical Tokens (`Hz 500`, `17025 ISO/IEC`)** | Isolates technical tokens (`500 Hz`, `32-bit`, `168 MHz`, `ISO/IEC 17025`, `250 kg`) into dedicated LTR runs (`<w:rtl w:val="0"/>`, `w:cs="Calibri"`, `w:lang="en-US"`). |
| **Reversed Jalali Dates** | Normalizes dates to Persian digits (`۱۴۰۵/۰۹/۱۲`) in non-RTL runs so Word renders Year-on-Left, Day-on-Right. |
| **Mixed Parentheses & Manual Bullets** | Strips manual Unicode bullets (`•`, `▪`, `●`), converts mixed Persian-Latin parentheses to `«...»`, normalizes Arabic `ي`/`ك` to `ی`/`ک`, and enforces ZWNJ (`U+200C`). |
| **Silent Layout Defects in PDF** | Runs `audit_docx_text_and_xml` (14+ XML/typography checks) and `audit_pdf_layout` (orphan headings, orphan last page, text overlap, margin overflow) via PyMuPDF. |
| **Fabricated / Unsourced Numbers** | `DataIntegrityGate` blocks document synthesis unless every required metric cites a registered source. |

---

## Architecture & Cross-Platform Support

- **Core Engine (Linux, macOS, Windows — Zero COM):** `TextSanitizer`, `normalize_docx_openxml`, `PersianDocxBuilder`, `DataIntegrityGate`, and `audit_docx_text_and_xml` / `audit_pdf_layout` run on pure `python-docx` + `pymupdf`.
- **Optional PDF Export Backends:**
  - **Windows:** `WordComPdfExporter` (`pip install persian-docx-harness[windows]`) uses Microsoft Word COM for pixel-accurate PDF rendering.
  - **Linux / macOS:** `LibreOfficePdfExporter` automatically uses headless `soffice` if installed.

---

## Installation

```bash
pip install -e .
# On Windows, to enable Microsoft Word COM PDF export:
pip install -e ".[windows]"
```

---

## Quickstart

```python
from persian_docx_harness import (
    DataIntegrityGate,
    DeliveryPipeline,
    HarnessConfig,
    PersianDocxBuilder,
)

gate = DataIntegrityGate("Neural-Signal-Benchmark")
gate.register_source("EXP-2026-01", "Laboratory Signal Acquisition Dataset (500 Hz)")
gate.add_metric("sampling_rate", 500, "EXP-2026-01", unit="Hz")

config = HarnessConfig(
    default_signatory_name="دکتر نمونه",
    default_signatory_title="سرپرست آزمایشگاه پردازش سیگنال",
)
pipeline = DeliveryPipeline("examples/output/scientific_persian_report.docx", config=config)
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
        "در این مطالعه، عملکرد معماری‌های LSTM و CNN با نرخ نمونه‌برداری 500 Hz و پردازنده 32-bit "
        "مطابق استاندارد ISO/IEC 17025 ارزیابی شده است.",
        bold_prefix="خلاصه علمی:",
    )
    builder.add_spec_table(
        headers=["ردیف", "معماری مدل", "خطای RMSE و زمان پاسخ"],
        rows=[
            ["۱", "شبکه LSTM دوطرفه", "خطای RMSE برابر 0.042 mV و تاخیر 12 ms"],
            ["۲", "شبکه CNN تک‌بعدی", "خطای RMSE برابر 0.068 mV و تاخیر 6 ms"],
        ],
        col_widths=[1.5, 5.0, 9.5],
    )
    builder.add_executive_signature()

result = pipeline.run(build_report, required_metrics=["sampling_rate"], export_pdf=True)
print(result)
```

---

## Running Tests

```bash
python -m pytest -v
```

```text
tests/test_auditor.py::test_auditor_catches_bidi_and_typography_defects PASSED [ 11%]
tests/test_builder.py::test_builder_creates_audit_clean_scientific_docx PASSED [ 22%]
tests/test_gatekeeper.py::test_data_integrity_gate_enforces_sources_and_exports_manifest PASSED [ 33%]
tests/test_gatekeeper.py::test_data_integrity_gate_rejects_ungrounded_metrics PASSED [ 44%]
tests/test_openxml.py::test_normalize_docx_openxml_sets_bidi_settings_and_isolates_tokens PASSED [ 55%]
tests/test_pipeline.py::test_delivery_pipeline_end_to_end PASSED         [ 66%]
tests/test_sanitizer.py::test_normalize_persian_text_arabic_chars_and_zwnj PASSED [ 77%]
tests/test_sanitizer.py::test_text_sanitizer_bullets_parens_and_slashes PASSED [ 88%]
tests/test_sanitizer.py::test_format_jalali_date_and_digits PASSED       [100%]

9 passed in 1.03s
```

---

## Agent Skill Integration (`SKILL.md`)

This repository includes a standard [`SKILL.md`](SKILL.md) at its root for AI coding agents (Claude Code, Cursor, Antigravity). Copy or link this repository into your agent's skills directory to enable automated zero-defect Persian DOCX generation and auditing.
