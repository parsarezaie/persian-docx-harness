# -*- coding: utf-8 -*-
"""persian-docx-harness: Cross-platform Persian-English DOCX engine, normalizer, and auditor."""

from .auditor import (
    audit_docx_text_and_xml,
    audit_pdf_layout,
    cleanup_audit_artifacts,
    print_audit_report,
    render_pdf_pages_to_images,
)
from .builder import PersianDocxBuilder
from .config import AuditConfig, FontConfig, HarnessConfig
from .gatekeeper import DataIntegrityError, DataIntegrityGate, GroundedMetric
from .openxml import normalize_docx_openxml
from .pipeline import DeliveryPipeline
from .sanitizer import (
    PERSIAN_REGEX,
    TECH_PATTERN,
    TextSanitizer,
    format_jalali_date,
    normalize_persian_text,
    to_persian_digits,
)

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "AuditConfig",
    "DataIntegrityError",
    "DataIntegrityGate",
    "DeliveryPipeline",
    "FontConfig",
    "GroundedMetric",
    "HarnessConfig",
    "PERSIAN_REGEX",
    "PersianDocxBuilder",
    "TECH_PATTERN",
    "TextSanitizer",
    "audit_docx_text_and_xml",
    "audit_pdf_layout",
    "cleanup_audit_artifacts",
    "format_jalali_date",
    "normalize_docx_openxml",
    "normalize_persian_text",
    "print_audit_report",
    "render_pdf_pages_to_images",
    "to_persian_digits",
]
