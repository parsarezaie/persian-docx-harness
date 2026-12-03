# -*- coding: utf-8 -*-
"""Zero-hallucination data grounding gatekeeper for engineering and scientific documents."""

import json
from pathlib import Path
from typing import Any, Dict, List, Optional


class DataIntegrityError(Exception):
    """Raised when an ungrounded, sourceless, or missing technical metric is detected."""


class GroundedMetric:
    """A verified technical metric bound to an explicit registered source."""

    def __init__(self, key: str, value: Any, source_ref: str, unit: Optional[str] = None, notes: str = ""):
        self.key = key
        self.value = value
        self.source_ref = source_ref
        self.unit = unit
        self.notes = notes

    def to_dict(self) -> Dict[str, Any]:
        return {
            "key": self.key,
            "value": self.value,
            "unit": self.unit,
            "source_ref": self.source_ref,
            "notes": self.notes,
        }


class DataIntegrityGate:
    """
    Mandatory pre-drafting gatekeeper that ensures every key metric cites
    a registered authoritative source (e.g., dataset, SOP, standard, lab log).
    """

    def __init__(self, project_name: str):
        self.project_name = project_name
        self.metrics: Dict[str, GroundedMetric] = {}
        self.sources: Dict[str, str] = {}

    def register_source(self, source_id: str, description_or_path: str) -> None:
        """Registers a verified data source."""
        if not source_id or not source_id.strip():
            raise DataIntegrityError("source_id cannot be empty.")
        self.sources[source_id] = description_or_path

    def add_metric(self, key: str, value: Any, source_id: str, unit: Optional[str] = None, notes: str = "") -> None:
        """Registers a metric bound to a previously registered source_id."""
        if not source_id or not source_id.strip():
            raise DataIntegrityError(
                f"Data Integrity Violation: Metric '{key}' has no source_id. "
                "Unverified or fabricated metrics are prohibited."
            )
        if source_id not in self.sources:
            raise DataIntegrityError(
                f"Data Integrity Violation: source_id '{source_id}' for metric '{key}' "
                "is not registered as an audited data source."
            )
        self.metrics[key] = GroundedMetric(key, value, source_id, unit, notes)

    def validate_payload(self, required_keys: List[str]) -> bool:
        """Verifies that all required metrics are present and grounded."""
        missing = [k for k in required_keys if k not in self.metrics]
        if missing:
            raise DataIntegrityError(
                f"Data Integrity Incomplete: Missing required grounded metrics: {missing}. "
                "Cannot proceed to document drafting without verified source data."
            )
        return True

    def export_data_manifest(self, output_path: str) -> Dict[str, Any]:
        """Exports a JSON provenance manifest alongside the generated document."""
        manifest = {
            "project": self.project_name,
            "sources": self.sources,
            "metrics": {k: v.to_dict() for k, v in self.metrics.items()},
        }
        Path(output_path).write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        return manifest
