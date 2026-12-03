# -*- coding: utf-8 -*-
import json
import pytest

from persian_docx_harness.gatekeeper import DataIntegrityError, DataIntegrityGate


def test_data_integrity_gate_enforces_sources_and_exports_manifest(tmp_path):
    gate = DataIntegrityGate("ThermalLab")
    gate.register_source("ISO-17025", "Calibration Certificate #402")
    gate.add_metric("uncertainty", 0.02, "ISO-17025", unit="%", notes="95% confidence")

    assert gate.validate_payload(["uncertainty"]) is True

    manifest_path = tmp_path / "manifest.json"
    gate.export_data_manifest(str(manifest_path))
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    assert data["project"] == "ThermalLab"
    assert data["metrics"]["uncertainty"]["value"] == 0.02


def test_data_integrity_gate_rejects_ungrounded_metrics():
    gate = DataIntegrityGate("ThermalLab")
    with pytest.raises(DataIntegrityError):
        gate.add_metric("ungrounded_val", 42, "")

    with pytest.raises(DataIntegrityError):
        gate.add_metric("unregistered_val", 42, "UNKNOWN-SOP")

    with pytest.raises(DataIntegrityError):
        gate.validate_payload(["missing_key"])
