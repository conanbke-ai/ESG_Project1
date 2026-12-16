from dataclasses import replace
from datetime import datetime, timedelta, timezone
from hashlib import sha256
import json
from pathlib import Path

import pandas as pd
import pytest

from solar_forecast.collectors import admission
from solar_forecast.collectors.admission_completion import (
    read_archived_admission_manifest, run_admission_with_completion,
)
from solar_forecast.datasets.generation_contract import GENERATION_COLUMNS
from solar_forecast.datasets.generation_revision_admission import (
    GenerationArtifactPair, bind_generation_revision_admission,
)
from solar_forecast.datasets.generation_revisions import (
    GenerationObservationKey, GenerationRevision, select_generation_revision,
)


COMPLETED = datetime(2026, 1, 1, 0, tzinfo=timezone.utc)
APPROVED = {
    GenerationObservationKey(datetime(2025, 12, 30, 10), "synthetic", "plant", "solar"): "synthetic:plant",
}


@pytest.fixture
def fixture(tmp_path):
    original = tmp_path / "provider.csv"
    original.write_bytes(b"synthetic provider bytes")
    silver = tmp_path / "silver" / "standardized.csv"
    silver.parent.mkdir()
    row = dict.fromkeys(GENERATION_COLUMNS, "")
    row.update(timestamp="2025-12-30 10:00:00", company="synthetic", plant_id="synthetic:plant",
               plant="plant", energy_source="solar", generation_mwh=1.0)
    pd.DataFrame([row]).to_csv(silver, index=False)

    def hashes():
        return sha256(original.read_bytes()).hexdigest(), sha256(silver.read_bytes()).hexdigest()

    raw_digest, silver_digest = hashes()
    pair = GenerationArtifactPair(str(original), raw_digest, str(silver), silver_digest)
    normalization = {"status": "completed", "source": str(original), "destination": str(silver)}
    artifacts = [
        {"path": str(original), "sha256": raw_digest, "role": "provider_original_bronze"},
        {"path": str(silver), "sha256": silver_digest, "role": "standardized_silver"},
    ]
    service = admission.CollectedGenerationAdmissionService(silver.parent, tmp_path / "admission.json")
    return service, pair, normalization, artifacts, tmp_path / "events"


def test_successful_saved_admission_produces_one_reusable_completion(fixture):
    service, pair, normalization, artifacts, events = fixture
    plain = service.run()
    plain_record, = json.loads(plain.manifest_path.read_bytes())["files"]
    assert not events.exists()

    def clock():
        stored, = json.loads(service.manifest_path.read_bytes())["files"]
        assert stored == plain_record and stored["status"] == "accepted"
        assert not list(events.glob("*.json"))
        return COMPLETED

    _, completion = run_admission_with_completion(
        service, pair, normalization=normalization, file_artifacts=artifacts, event_dir=events, clock=clock,
    )
    item, = events.glob("*.json")
    first_bytes = item.read_bytes()
    proof = json.loads(first_bytes)
    assert completion.validated_and_admitted_at == COMPLETED
    assert proof["admission_manifest_sha256"] == sha256(service.manifest_path.read_bytes()).hexdigest()

    def do_not_retime():
        pytest.fail("A repeated admission must reuse the existing timestamp")

    _, repeated = run_admission_with_completion(
        service, pair, normalization=normalization, file_artifacts=artifacts, event_dir=events, clock=do_not_retime,
    )
    assert repeated == completion and item.read_bytes() == first_bytes
    revision = GenerationRevision(
        "synthetic", "synthetic:plant", datetime(2025, 12, 30, 10), 1.0, None,
        company="synthetic", plant="plant", energy_source="solar",
    )
    bound = bind_generation_revision_admission(
        revision, pair, normalization=normalization, file_artifacts=artifacts,
        admission=plain_record, completions=[completion],
        admission_manifest_bytes=read_archived_admission_manifest(events, completion.admission_manifest_sha256),
    )
    assert bound.rejection_reason is None
    assert select_generation_revision(
        [bound.revision],
        approved_observations=APPROVED,
        forecast_cutoff=COMPLETED,
    ).revision is None
    selected = select_generation_revision(
        [bound.revision],
        approved_observations=APPROVED,
        forecast_cutoff=COMPLETED + timedelta(minutes=1),
    )
    assert selected.revision.generation_mwh == 1.0


@pytest.mark.parametrize("failure", ["raw_hash", "silver_hash", "rejected", "write_failure", "interrupted"])
def test_incomplete_or_mismatched_admission_does_not_emit(fixture, monkeypatch, failure):
    service, pair, normalization, artifacts, events = fixture

    if failure == "raw_hash":
        Path(pair.original_path).write_bytes(b"changed raw")
    elif failure == "silver_hash":
        with Path(pair.silver_path).open("ab") as stream:
            stream.write(b"\n")
    elif failure == "rejected":
        Path(pair.silver_path).write_bytes(b"incomplete\n0\n")
    elif failure == "write_failure":
        def fail(*args):
            raise OSError("synthetic manifest failure")
        monkeypatch.setattr(admission, "write_json_atomic", fail)
    else:
        def interrupt(*args):
            raise KeyboardInterrupt()
        monkeypatch.setattr(admission, "write_json_atomic", interrupt)

    def run():
        return run_admission_with_completion(
            service, pair, normalization=normalization, file_artifacts=artifacts, event_dir=events,
            clock=lambda: pytest.fail("No completion clock read without a committed valid admission"),
        )

    if failure in {"write_failure", "interrupted"}:
        with pytest.raises(OSError if failure == "write_failure" else KeyboardInterrupt):
            run()
    else:
        _, completion = run()
        assert completion is None
    assert not events.exists()


def test_interrupted_event_publish_exposes_no_partial_evidence(fixture, monkeypatch):
    service, pair, normalization, artifacts, events = fixture

    def interrupted_link(*args):
        raise KeyboardInterrupt()

    monkeypatch.setattr("solar_forecast.collectors.admission_completion.os.link", interrupted_link)
    with pytest.raises(KeyboardInterrupt):
        run_admission_with_completion(
            service, pair, normalization=normalization, file_artifacts=artifacts,
            event_dir=events, clock=lambda: COMPLETED,
        )
    assert service.manifest_path.exists()
    assert not list(events.rglob("*.json"))



def _emit(fixture, when):
    service, pair, normalization, artifacts, events = fixture
    _, completion = run_admission_with_completion(
        service, pair, normalization=normalization, file_artifacts=artifacts,
        event_dir=events, clock=lambda: when,
    )
    return completion


def _bind(fixture, event, record, manifest):
    _, pair, normalization, artifacts, _ = fixture
    revision = GenerationRevision(
        "synthetic", "synthetic:plant", datetime(2025, 12, 30, 10), 1.0, None,
        company="synthetic", plant="plant", energy_source="solar",
    )
    return bind_generation_revision_admission(
        revision, pair, normalization=normalization, file_artifacts=artifacts,
        admission=record, completions=[event], admission_manifest_bytes=manifest,
    )


def test_immutable_body_original_approval_survives_manifest_replacement(fixture, monkeypatch):
    service, _, _, _, events = fixture
    first = COMPLETED + timedelta(hours=3)
    second = COMPLETED + timedelta(hours=6)

    class Clock(datetime):
        value = first

        @classmethod
        def now(cls, tz=None):
            return cls.value

    monkeypatch.setattr(admission, "datetime", Clock)
    event = _emit(fixture, first)
    original = service.manifest_path.read_bytes()
    original_row, = json.loads(original)["files"]
    assert read_archived_admission_manifest(events, event.admission_manifest_sha256) == original

    Clock.value = second
    repeated = _emit(fixture, second)
    latest = service.manifest_path.read_bytes()
    latest_row, = json.loads(latest)["files"]
    assert latest != original and latest_row == original_row
    assert repeated == event and event.validated_and_admitted_at == first
    assert len(list(events.glob("*.json"))) == 1

    accepted = _bind(fixture, event, original_row, original)
    assert accepted.rejection_reason is None
    selection = select_generation_revision(
        [accepted.revision], approved_observations=APPROVED, forecast_cutoff=COMPLETED + timedelta(hours=4),
    )
    assert selection.revision.validated_and_admitted_at == first
    cross_bound = _bind(fixture, event, latest_row, latest)
    assert cross_bound.rejection_reason == "completion_manifest_sha256_mismatch"


@pytest.mark.parametrize("damage", ["missing", "tampered"])
def test_immutable_body_does_not_retime_or_block_a_distinct_pair(fixture, damage):
    service, pair, normalization, _, events = fixture
    event = _emit(fixture, COMPLETED)
    original = service.manifest_path.read_bytes()
    row, = json.loads(original)["files"]
    body = events / "manifests" / f"{event.admission_manifest_sha256}.json"
    if damage == "missing":
        body.unlink()
        evidence = None
        reason = "completion_manifest_missing"
    else:
        evidence = original + b" "
        body.write_bytes(evidence)
        reason = "completion_manifest_sha256_mismatch"
    with pytest.raises(ValueError, match=reason):
        _emit(fixture, COMPLETED + timedelta(hours=3))
    assert len(list(events.glob("*.json"))) == 1
    rejected = _bind(fixture, event, row, evidence)
    assert rejected.rejection_reason == reason and rejected.revision.validated_and_admitted_at is None

    raw = Path(pair.original_path)
    silver = Path(pair.silver_path)
    raw.write_bytes(raw.read_bytes() + b"\nnew provider edition")
    updated = pd.read_csv(silver)
    updated["generation_mwh"] = 2.0
    updated.to_csv(silver, index=False)
    new_pair = replace(pair, original_sha256=sha256(raw.read_bytes()).hexdigest(),
                       silver_sha256=sha256(silver.read_bytes()).hexdigest())
    artifacts = [
        {"path": str(raw), "sha256": new_pair.original_sha256, "role": "provider_original_bronze"},
        {"path": str(silver), "sha256": new_pair.silver_sha256, "role": "standardized_silver"},
    ]
    new_event = _emit((service, new_pair, normalization, artifacts, events), COMPLETED + timedelta(hours=4))
    assert new_event.validated_and_admitted_at == COMPLETED + timedelta(hours=4)
    assert len(list(events.glob("*.json"))) == 2


def test_immutable_body_interrupted_preservation_prevents_event(fixture, monkeypatch):
    service, _, _, _, events = fixture

    def stop(source, destination):
        assert destination.parent == events / "manifests"
        raise KeyboardInterrupt()

    monkeypatch.setattr("solar_forecast.collectors.admission_completion.os.link", stop)
    with pytest.raises(KeyboardInterrupt):
        _emit(fixture, COMPLETED)
    assert service.manifest_path.exists()
    assert not list(events.rglob("*.json"))
