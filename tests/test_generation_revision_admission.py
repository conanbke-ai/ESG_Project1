from dataclasses import replace
from datetime import datetime, timedelta, timezone
from hashlib import sha256
import json

import pytest

from solar_forecast.datasets.generation_revision_admission import (
    AdmissionCompletion,
    DownloadObservation,
    GenerationArtifactPair,
    bind_generation_revision_admission,
)
from solar_forecast.datasets.generation_revisions import (
    GenerationObservationKey, GenerationRevision, select_generation_revision,
)


FIRST = datetime(2025, 1, 2, tzinfo=timezone.utc)
LATER = FIRST + timedelta(days=1)
APPROVED = {
    GenerationObservationKey(datetime(2025, 1, 1, 10), "synthetic", "plant", "solar"): "synthetic:plant",
    GenerationObservationKey(datetime(2025, 1, 1, 10), "synthetic", "other", "solar"): "synthetic:other",
}


def evidence(value, completed_at):
    original = sha256(f"provider,{value}".encode()).hexdigest()
    silver = sha256(f"generation_mwh,{value}".encode()).hexdigest()
    pair = GenerationArtifactPair("raw/month.csv", original, "silver/month.csv", silver)
    admission = {"status": "accepted", "source": pair.silver_path, "source_sha256": silver}
    manifest_bytes = json.dumps({
        "contract": "collector-generation-admission.v1",
        "created_at": completed_at.isoformat(),
        "files": [admission],
    }).encode()
    return {
        "revision": GenerationRevision(
            f"edition-{value}", "synthetic:plant", datetime(2025, 1, 1, 10), value, None,
            company="synthetic", plant="plant", energy_source="solar",
        ),
        "pair": pair,
        "normalization": {"status": "completed", "source": pair.original_path, "destination": pair.silver_path},
        "file_artifacts": [
            {"path": pair.original_path, "sha256": original, "role": "provider_original_bronze"},
            {"path": pair.silver_path, "sha256": silver, "role": "standardized_silver"},
        ],
        "admission": admission,
        "admission_manifest_bytes": manifest_bytes,
        "completions": (
            AdmissionCompletion(original, silver, completed_at, sha256(manifest_bytes).hexdigest()),
        ),
        "download_observation": DownloadObservation(original, completed_at - timedelta(hours=1)),
    }


def test_completion_binds_the_two_editions_to_the_same_as_of_selection():
    old = bind_generation_revision_admission(**evidence(1.0, FIRST))
    new = bind_generation_revision_admission(**evidence(2.0, LATER))
    assert old.rejection_reason is new.rejection_reason is None
    assert new.download_completed_observed_at_utc == LATER - timedelta(hours=1)
    candidates = [new.revision, old.revision]

    before = select_generation_revision(
        candidates,
        approved_observations=APPROVED,
        forecast_cutoff=LATER - timedelta(minutes=5),
    )
    after = select_generation_revision(
        candidates,
        approved_observations=APPROVED,
        forecast_cutoff=LATER + timedelta(minutes=5),
    )

    assert before.revision.generation_mwh == 1.0
    assert after.revision.generation_mwh == 2.0


@pytest.mark.parametrize(
    ("failure", "reason"),
    [
        ("old_original", "original_artifact_not_confirmed"),
        ("old_silver", "silver_artifact_not_confirmed"),
        ("missing_silver", "silver_artifact_not_confirmed"),
        ("failed_normalization", "normalization_not_confirmed"),
        ("rejected_silver", "silver_admission_not_confirmed"),
        ("old_silver_admission", "silver_admission_not_confirmed"),
        ("missing_completion", "missing_validation_admission_completion"),
        ("old_completion", "completion_sha256_mismatch"),
        ("naive_completion", "completion_time_requires_timezone"),
        ("early_completion", "completion_precedes_download_observation"),
    ],
)
def test_unconfirmed_revision_never_passes_time_to_selection(failure, reason):
    previous = evidence(1.0, FIRST)
    corrected = evidence(2.0, LATER)
    corrected["revision"] = replace(corrected["revision"], validated_and_admitted_at=FIRST)
    if failure == "old_original":
        corrected["file_artifacts"][0] = previous["file_artifacts"][0]
    elif failure == "old_silver":
        corrected["file_artifacts"][1] = previous["file_artifacts"][1]
    elif failure == "missing_silver":
        corrected["file_artifacts"].pop()
    elif failure == "failed_normalization":
        corrected["normalization"]["status"] = "failed"
    elif failure == "rejected_silver":
        corrected["admission"]["status"] = "rejected"
    elif failure == "old_silver_admission":
        corrected["admission"] = previous["admission"]
    elif failure == "missing_completion":
        corrected["completions"] = ()
    elif failure == "old_completion":
        corrected["completions"] = previous["completions"]
    elif failure == "naive_completion":
        corrected["completions"] = (replace(
            corrected["completions"][0], validated_and_admitted_at=LATER.replace(tzinfo=None),
        ),)
    elif failure == "early_completion":
        corrected["completions"] = (replace(
            corrected["completions"][0], validated_and_admitted_at=FIRST,
        ),)

    bound = bind_generation_revision_admission(**corrected)
    assert bound.rejection_reason == reason
    assert bound.revision.validated_and_admitted_at is None
    result = select_generation_revision(
        [bound.revision, bind_generation_revision_admission(**previous).revision],
        approved_observations=APPROVED, forecast_cutoff=LATER + timedelta(days=1),
    )
    assert result.revision.generation_mwh == 1.0
    assert result.missing_validation_admission_time == ("edition-2.0",)


@pytest.mark.parametrize("reverse", [False, True])
def test_conflicting_completion_times_quarantine_only_that_edition(reverse):
    early = LATER + timedelta(hours=3)
    late = LATER + timedelta(hours=6)
    cutoff = LATER + timedelta(hours=4)
    old = evidence(1.0, FIRST)
    new = evidence(2.0, late)
    new["download_observation"] = None
    other = evidence(3.0, FIRST)
    other["revision"] = replace(other["revision"], plant_id="synthetic:other", plant="other")
    late_event, = new["completions"]
    early_event = replace(
        late_event,
        validated_and_admitted_at=early.astimezone(timezone(timedelta(hours=9))),
    )
    unambiguous = bind_generation_revision_admission(**new)
    assert unambiguous.rejection_reason is None
    assert select_generation_revision(
        [unambiguous.revision],
        approved_observations=APPROVED,
        forecast_cutoff=cutoff,
    ).revision is None

    early_only = bind_generation_revision_admission(**{**new, "completions": (early_event,)})
    premature = select_generation_revision(
        [early_only.revision],
        approved_observations=APPROVED,
        forecast_cutoff=cutoff,
    )
    assert premature.revision.generation_mwh == 2.0

    events = (*old["completions"], early_event, late_event, *other["completions"])
    if reverse:
        events = tuple(reversed(events))
    new["completions"] = old["completions"] = other["completions"] = events
    checked = bind_generation_revision_admission(**new)
    assert checked.rejection_reason == "conflicting_validation_admission_completion_times"
    assert checked.revision.validated_and_admitted_at is None

    previous = bind_generation_revision_admission(**old)
    selected = select_generation_revision(
        [checked.revision, previous.revision],
        approved_observations=APPROVED,
        forecast_cutoff=cutoff,
    )
    assert selected.revision.generation_mwh == 1.0
    assert selected.missing_validation_admission_time == ("edition-2.0",)
    unrelated = bind_generation_revision_admission(**other)
    assert unrelated.rejection_reason is None
    assert select_generation_revision(
        [unrelated.revision], approved_observations=APPROVED, forecast_cutoff=cutoff,
    ).revision.generation_mwh == 3.0


@pytest.mark.parametrize("reverse", [False, True])
def test_duplicate_completion_event_produces_one_eligible_revision(reverse):
    bundle = evidence(2.0, LATER)
    original, = bundle["completions"]
    kst_event = replace(
        original,
        validated_and_admitted_at=LATER.astimezone(timezone(timedelta(hours=9))),
    )
    events = (original, original, kst_event)
    bundle["completions"] = tuple(reversed(events)) if reverse else events

    bound = bind_generation_revision_admission(**bundle)
    assert bound.rejection_reason is None
    result = select_generation_revision(
        [bound.revision],
        approved_observations=APPROVED,
        forecast_cutoff=LATER + timedelta(hours=1),
    )
    assert result.revision.generation_mwh == 2.0
    assert result.revision.validated_and_admitted_at == LATER
    assert result.missing_validation_admission_time == ()



@pytest.mark.parametrize(
    ("case", "reason", "expected"),
    [
        ("verified", None, 2.0),
        ("direct_without_digest", "completion_manifest_sha256_missing", 1.0),
        ("missing_body", "completion_manifest_missing", 1.0),
        ("replaced_body", "completion_manifest_sha256_mismatch", 1.0),
    ],
)
def test_selection_requires_verified_manifest(case, reason, expected):
    earlier = bind_generation_revision_admission(**evidence(1.0, FIRST))
    corrected = evidence(2.0, LATER + timedelta(hours=3))
    initial = corrected["admission_manifest_bytes"]
    event, = corrected["completions"]
    if case == "direct_without_digest":
        corrected["completions"] = (
            AdmissionCompletion(event.original_sha256, event.silver_sha256, event.validated_and_admitted_at),
        )
    if case == "missing_body":
        corrected["admission_manifest_bytes"] = None
    if case == "replaced_body":
        next_manifest = json.loads(initial)
        next_manifest["created_at"] = (LATER + timedelta(hours=6)).isoformat()
        corrected["admission_manifest_bytes"] = json.dumps(next_manifest).encode()
        assert next_manifest["files"] == json.loads(initial)["files"]

    checked = bind_generation_revision_admission(**corrected)
    assert checked.rejection_reason == reason
    if reason is not None:
        assert checked.revision.validated_and_admitted_at is None
    selected = select_generation_revision(
        [earlier.revision, checked.revision], approved_observations=APPROVED, forecast_cutoff=LATER + timedelta(hours=4),
    )
    assert selected.revision.generation_mwh == expected
