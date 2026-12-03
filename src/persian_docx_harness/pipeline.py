# -*- coding: utf-8 -*-
"""Deterministic 4-phase delivery pipeline for Persian-English technical documents."""

from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from .auditor import (
    audit_docx_text_and_xml,
    audit_pdf_layout,
    cleanup_audit_artifacts,
    render_pdf_pages_to_images,
)
from .backends import PdfExporter, get_default_pdf_exporter
from .builder import PersianDocxBuilder
from .config import HarnessConfig
from .gatekeeper import DataIntegrityError, DataIntegrityGate


class DeliveryPipeline:
    """
    Unified deterministic pipeline:
    1. DataIntegrityGate validation (optional)
    2. Template auto-discovery & inheritance
    3. Cross-platform DOCX synthesis + OpenXML BiDi/token normalization
    4. XML/typography audit + optional PDF export & PyMuPDF layout audit
    """

    def __init__(
        self,
        output_docx_path: str,
        template_path: Optional[str] = None,
        config: Optional[HarnessConfig] = None,
        pdf_exporter: Optional[PdfExporter] = None,
    ):
        self.output_docx_path = Path(output_docx_path).resolve()
        self.output_pdf_path = self.output_docx_path.with_suffix(".pdf")
        self.output_dir = self.output_docx_path.parent
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.template_path = template_path
        self.config = config or HarnessConfig()
        self.pdf_exporter = pdf_exporter
        self.data_gate: Optional[DataIntegrityGate] = None

    def set_data_gate(self, gate: DataIntegrityGate) -> None:
        self.data_gate = gate

    def resolve_template(self) -> Optional[str]:
        if self.template_path and Path(self.template_path).exists():
            return str(Path(self.template_path).resolve())
        return PersianDocxBuilder.discover_template(str(self.output_dir))

    def run(
        self,
        build_fn: Callable[[PersianDocxBuilder], None],
        required_metrics: Optional[List[str]] = None,
        export_pdf: bool = True,
        keep_visual_images: bool = False,
    ) -> Dict[str, Any]:
        manifest: Dict[str, Any] = {
            "status": "FAILED",
            "docx": str(self.output_docx_path),
            "pdf": None,
            "template_used": None,
            "rendered_pages": 0,
            "errors": [],
        }

        # Phase 1: Data Integrity Check
        if self.data_gate and required_metrics:
            try:
                self.data_gate.validate_payload(required_metrics)
                manifest_path = self.output_dir / f"{self.output_docx_path.stem}_data_manifest.json"
                self.data_gate.export_data_manifest(str(manifest_path))
            except DataIntegrityError as die:
                manifest["errors"].append(f"Phase 1 Failure: {die}")
                return manifest

        # Phase 2: Template Discovery
        tpl = self.resolve_template()
        manifest["template_used"] = tpl

        # Phase 3: Cross-platform DOCX Synthesis & OpenXML Normalization
        try:
            with PersianDocxBuilder(template_path=tpl, config=self.config) as builder:
                build_fn(builder)
                builder.save(str(self.output_docx_path), normalize=True, audit=False)
        except Exception as exc:
            manifest["errors"].append(f"Phase 3 Build Failure: {exc}")
            return manifest

        # Phase 4a: DOCX XML & Typography Audit
        docx_issues = audit_docx_text_and_xml(str(self.output_docx_path), config=self.config.audit)
        if docx_issues:
            manifest["errors"].extend([f"DOCX Issue: {iss['detail']} at {iss['location']}" for iss in docx_issues])
            return manifest

        # Phase 4b: Optional PDF Export & Layout Audit
        if export_pdf:
            exporter = self.pdf_exporter or get_default_pdf_exporter()
            if exporter is not None:
                try:
                    if exporter.export_pdf(str(self.output_docx_path), str(self.output_pdf_path)):
                        manifest["pdf"] = str(self.output_pdf_path)
                        pdf_issues = audit_pdf_layout(str(self.output_pdf_path), config=self.config.audit)
                        if pdf_issues:
                            manifest["errors"].extend(
                                [f"PDF Issue: {iss['detail']} at {iss.get('location', '')}" for iss in pdf_issues]
                            )
                            return manifest
                        img_dir = self.output_dir / f".audit_{self.output_docx_path.stem}"
                        images = render_pdf_pages_to_images(str(self.output_pdf_path), str(img_dir))
                        manifest["rendered_pages"] = len(images)
                        if not keep_visual_images:
                            cleanup_audit_artifacts(str(img_dir))
                except Exception as exc:
                    manifest["errors"].append(f"PDF Export Warning: {exc}")

        manifest["status"] = "PASS"
        return manifest
