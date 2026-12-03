# -*- coding: utf-8 -*-
"""Configuration dataclasses for persian-docx-harness."""

from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional, Set, Tuple


DEFAULT_ALLOWED_ENGLISH_TERMS: Set[str] = {
    "R&D", "CEO", "CTO", "CFO", "ISO", "ISIRI", "SOP", "DAX", "Power BI",
    "API", "UI", "UX", "IT", "CRM", "ERP", "B2B", "B2C", "LIMS",
    "OpenXML", "COM", "PDF", "DOCX", "XML", "JSON", "AI", "ML", "LLM",
    "LSTM", "CNN", "RMSE", "MAE", "MAPE", "FFT", "SNR", "IEEE", "ASTM",
}


@dataclass
class FontConfig:
    """Dual-script typography configuration."""

    latin_font: str = "Calibri"
    persian_font: str = "B Nazanin"
    allowed_persian_fonts: Tuple[str, ...] = ("B Nazanin", "B Nazanin Bold", "Calibri")
    body_size_pt: float = 12.0
    heading_size_pt: float = 12.0
    title_size_pt: float = 14.0
    table_size_pt: float = 9.0
    metadata_size_pt: float = 9.0


@dataclass
class AuditConfig:
    """Configurable rules for DOCX XML and PDF layout auditing."""

    guards_path: Optional[Path] = None
    forbidden_terms: Tuple[str, ...] = ()
    forbidden_prose_terms: Tuple[str, ...] = ()
    allowed_english_terms: Set[str] = field(default_factory=lambda: set(DEFAULT_ALLOWED_ENGLISH_TERMS))
    enforce_metadata_bar_rules: bool = True
    enforce_callout_placeholder_only: bool = True
    ignore_header_footer_markers: Tuple[str, ...] = ()
    min_cell_margin_dxa: int = 50
    min_exact_row_height_dxa: int = 300
    orphan_heading_y_ratio: float = 0.88
    orphan_last_page_min_lines: int = 8
    orphan_last_page_min_height_ratio: float = 0.25


@dataclass
class HarnessConfig:
    """Top-level configuration for document building, normalization, and auditing."""

    fonts: FontConfig = field(default_factory=FontConfig)
    audit: AuditConfig = field(default_factory=AuditConfig)
    default_signatory_name: str = ""
    default_signatory_title: str = ""
    default_formal_prefix: str = "با احترام"
    max_table_width_cm: float = 16.0
    page_width_cm: float = 21.0
    page_height_cm: float = 29.7
    page_margin_cm: float = 2.5
    bidi_locale: str = "fa-IR"
    latin_locale: str = "en-US"
