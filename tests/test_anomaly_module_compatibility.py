"""기존 이상징후 이벤트 형식과 소비자 계약을 보존한다."""

import hashlib

import pytest

from solar_forecast.anomalies import event_batch, events, influence_policy, policy
from solar_forecast.notifications import models


def sample_event():
    return {
        "event_contract": event_batch.EVENT_CONTRACT,
        "scope": "operational",
        "energy_source": "solar",
        "detector_role": "deployed",
        "signal_type": "residual_threshold_exceeded",
        "timestamp": "2026-08-31T01:00:00+00:00",
        "model": "hybrid",
        "audience": "plant_manager",
        "route_key": "plant:fixture-001:manager",
        "interpretation_limit": policy.INTERPRETATION_LIMIT,
        "detected_at": "2026-08-31T01:05:00+00:00",
        "region": "전북특별자치도",
        "threshold": 2.0,
        "threshold_unit": "MWh",
        "threshold_source": "calibration",
        "exceedance_ratio": 2.0,
        "plant_id": "fixture-001",
        "plant": "테스트태양광",
        "y_true": 1.0,
        "y_pred": 5.0,
    }


def test_legacy_modules_share_implementations_with_notification_consumer():
    assert events.write_operational_event_batch is event_batch.write_operational_event_batch
    assert events.verify_operational_event_batch is event_batch.verify_operational_event_batch
    assert events.OperationalEventBatch is event_batch.OperationalEventBatch
    assert models.stable_operational_event_id is event_batch.stable_operational_event_id
    assert models.validate_influence_factor is policy.validate_influence_factor
    assert policy.validate_influence_factor is influence_policy.validate_influence_factor


def test_batch_integrity_and_contact_rejection(tmp_path):
    event = sample_event()
    batch = events.write_operational_event_batch(
        [event], tmp_path / "valid", run_id="fixture", detector_version="v1"
    )
    verified = event_batch.verify_operational_event_batch(batch.events_path, batch.manifest_path)
    assert verified.event_count == 1
    assert verified.sha256 == hashlib.sha256(batch.events_path.read_bytes()).hexdigest()
    record, = verified.records()
    assert record["event_id"] == event_batch.operational_event_id({**event, "detector_version": "v1"})
    alert = models.AnomalyAlert.from_operational_event(record)
    assert alert.event_id == record["event_id"]
    assert alert.actual_mwh == 1.0
    with pytest.raises(ValueError, match="cannot contain contacts"):
        events.write_operational_event_batch(
            [{**event, "nested": {"phone": "fixture"}}],
            tmp_path / "invalid",
            run_id="fixture",
            detector_version="v1",
        )
    batch.events_path.write_bytes(batch.events_path.read_bytes() + b" ")
    with pytest.raises(ValueError, match="SHA-256"):
        events.verify_operational_event_batch(batch.events_path, batch.manifest_path)
