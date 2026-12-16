"""Bind opt-in admission completion evidence to a generation revision."""

from collections.abc import Mapping, Sequence
from dataclasses import dataclass, replace
from datetime import datetime, timezone
from hashlib import sha256
import json
import re

from .generation_revisions import GenerationRevision


@dataclass(frozen=True)
class GenerationArtifactPair:
    """Paths and independently verified SHA-256 digests for the supplied edition."""

    original_path: str
    original_sha256: str
    silver_path: str
    silver_sha256: str


@dataclass(frozen=True)
class AdmissionCompletion:
    original_sha256: str
    silver_sha256: str
    validated_and_admitted_at: datetime
    admission_manifest_sha256: str | None = None


@dataclass(frozen=True)
class DownloadObservation:
    original_sha256: str
    download_completed_observed_at: datetime


@dataclass(frozen=True)
class RevisionAdmissionBinding:
    revision: GenerationRevision
    rejection_reason: str | None = None
    download_completed_observed_at_utc: datetime | None = None


def _match_artifact(
    artifacts: Sequence[Mapping[str, object]], path: str, role: str, digest: str,
) -> bool:
    matches = [item for item in artifacts if item.get("path") == path]
    return (
        len(matches) == 1
        and matches[0].get("role") == role
        and matches[0].get("sha256") == digest
    )


def verify_generation_artifacts(
    pair: GenerationArtifactPair,
    normalization: Mapping[str, object],
    file_artifacts: Sequence[Mapping[str, object]],
) -> str | None:
    """Check the normalized original-to-Silver link and both declared hashes."""

    digests = (pair.original_sha256, pair.silver_sha256)
    if not all(re.fullmatch(r"[0-9a-f]{64}", digest) for digest in digests):
        return "invalid_artifact_sha256"
    if (
        normalization.get("status") != "completed"
        or normalization.get("source") != pair.original_path
        or normalization.get("destination") != pair.silver_path
    ):
        return "normalization_not_confirmed"
    if not _match_artifact(file_artifacts, pair.original_path, "provider_original_bronze", pair.original_sha256):
        return "original_artifact_not_confirmed"
    if not _match_artifact(file_artifacts, pair.silver_path, "standardized_silver", pair.silver_sha256):
        return "silver_artifact_not_confirmed"
    return None


def accepted_silver_row(
    manifest_bytes: bytes, pair: GenerationArtifactPair,
) -> Mapping[str, object] | None:
    """Extract the single approved record for this Silver artifact."""

    try:
        manifest = json.loads(manifest_bytes)
    except (UnicodeDecodeError, json.JSONDecodeError):
        return None
    if not isinstance(manifest, dict) or manifest.get("contract") != "collector-generation-admission.v1":
        return None
    rows = manifest.get("files")
    if not isinstance(rows, list) or any(not isinstance(row, dict) for row in rows):
        return None
    matches = [row for row in rows if row.get("source") == pair.silver_path]
    if len(matches) != 1:
        return None
    row, = matches
    if row.get("status") != "accepted" or row.get("source_sha256") != pair.silver_sha256:
        return None
    return row


def bind_generation_revision_admission(
    revision: GenerationRevision,
    pair: GenerationArtifactPair,
    *,
    normalization: Mapping[str, object],
    file_artifacts: Sequence[Mapping[str, object]],
    admission: Mapping[str, object],
    completions: Sequence[AdmissionCompletion] = (),
    admission_manifest_bytes: bytes | None = None,
    download_observation: DownloadObservation | None = None,
) -> RevisionAdmissionBinding:
    """Connect a collector manifest and accepted Silver row to explicit evidence.

    Paths match exact manifest strings. The caller supplies verified byte digests
    and all trusted completion events for the edition. Events for other digest
    pairs are independent. This function reads no files and derives no times
    from run metadata, filenames, or the download observation.
    """

    unbound = replace(revision, validated_and_admitted_at=None)

    def reject(reason: str) -> RevisionAdmissionBinding:
        return RevisionAdmissionBinding(unbound, reason)

    artifact_error = verify_generation_artifacts(pair, normalization, file_artifacts)
    if artifact_error is not None:
        return reject(artifact_error)
    digests = (pair.original_sha256, pair.silver_sha256)
    if (
        admission.get("status") != "accepted"
        or admission.get("source") != pair.silver_path
        or admission.get("source_sha256") != pair.silver_sha256
    ):
        return reject("silver_admission_not_confirmed")
    if not completions:
        return reject("missing_validation_admission_completion")
    matched = [
        event
        for event in completions
        if (event.original_sha256, event.silver_sha256) == digests
    ]
    if not matched:
        return reject("completion_sha256_mismatch")
    times = [event.validated_and_admitted_at for event in matched]
    if any(completed_at.utcoffset() is None for completed_at in times):
        return reject("completion_time_requires_timezone")
    completed_instants = {completed_at.astimezone(timezone.utc) for completed_at in times}
    if len(completed_instants) != 1:
        return reject("conflicting_validation_admission_completion_times")
    completed_utc, = completed_instants

    manifest_digests = {event.admission_manifest_sha256 for event in matched}
    if None in manifest_digests:
        return reject("completion_manifest_sha256_missing")
    if len(manifest_digests) != 1:
        return reject("conflicting_completion_manifest_digests")
    manifest_digest, = manifest_digests
    if admission_manifest_bytes is None:
        return reject("completion_manifest_missing")
    if sha256(admission_manifest_bytes).hexdigest() != manifest_digest:
        return reject("completion_manifest_sha256_mismatch")
    if accepted_silver_row(admission_manifest_bytes, pair) != admission:
        return reject("completion_manifest_admission_mismatch")

    observed_utc = None
    if download_observation is not None:
        observed_at = download_observation.download_completed_observed_at
        if download_observation.original_sha256 != pair.original_sha256 or observed_at.utcoffset() is None:
            return reject("download_observation_not_confirmed")
        observed_utc = observed_at.astimezone(timezone.utc)
        if completed_utc < observed_utc:
            return reject("completion_precedes_download_observation")

    return RevisionAdmissionBinding(
        replace(unbound, validated_and_admitted_at=completed_utc),
        download_completed_observed_at_utc=observed_utc,
    )
