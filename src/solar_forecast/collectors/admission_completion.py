"""Opt-in, write-once completion evidence for an accepted artifact pair."""

from collections.abc import Callable, Mapping, Sequence
from datetime import datetime, timezone
from hashlib import sha256
import json
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from solar_forecast.collectors.admission import (
    CollectedGenerationAdmissionResult,
    CollectedGenerationAdmissionService,
)
from solar_forecast.datasets.generation_revision_admission import (
    AdmissionCompletion,
    GenerationArtifactPair,
    accepted_silver_row,
    verify_generation_artifacts,
)
from solar_forecast.infrastructure.artifact_store import sha256_file


def read_archived_admission_manifest(event_dir: Path, digest: str) -> bytes:
    if not re.fullmatch(r"[0-9a-f]{64}", digest):
        raise ValueError("completion_manifest_sha256_invalid")
    path = event_dir / "manifests" / f"{digest}.json"
    try:
        data = path.read_bytes()
    except FileNotFoundError as exc:
        raise ValueError(f"completion_manifest_missing: {path}") from exc
    if sha256(data).hexdigest() != digest:
        raise ValueError(f"completion_manifest_sha256_mismatch: {path}")
    return data


def _publish_once(destination: Path, contents: bytes) -> bool:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, suffix=".tmp", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        temporary.write_bytes(contents)
        try:
            os.link(temporary, destination)
        except FileExistsError:
            return False
        return True
    finally:
        temporary.unlink()


def _read_completion(path: Path, pair: GenerationArtifactPair) -> AdmissionCompletion:
    document = json.loads(path.read_bytes())
    if (
        document.get("contract") != "generation-admission-completion.v1"
        or document.get("original_sha256") != pair.original_sha256
        or document.get("silver_sha256") != pair.silver_sha256
    ):
        raise ValueError(f"Invalid admission completion evidence at {path}")
    completed = datetime.fromisoformat(document["validated_and_admitted_at"])
    if completed.utcoffset() is None:
        raise ValueError(f"Admission completion time must be timezone-aware at {path}")
    digest = document.get("admission_manifest_sha256")
    if not isinstance(digest, str):
        raise ValueError("completion_manifest_sha256_missing")
    body = read_archived_admission_manifest(path.parent, digest)
    if accepted_silver_row(body, pair) is None:
        raise ValueError("completion_manifest_admission_mismatch")
    return AdmissionCompletion(
        pair.original_sha256, pair.silver_sha256, completed.astimezone(timezone.utc), digest,
    )


def run_admission_with_completion(
    service: CollectedGenerationAdmissionService,
    pair: GenerationArtifactPair,
    *,
    normalization: Mapping[str, object],
    file_artifacts: Sequence[Mapping[str, object]],
    event_dir: Path,
    clock: Callable[[], datetime] | None = None,
) -> tuple[CollectedGenerationAdmissionResult, AdmissionCompletion | None]:
    """Run admission and publish at most one completion record for the supplied pair."""

    if verify_generation_artifacts(pair, normalization, file_artifacts) is not None:
        return service.run(), None
    event_path = event_dir / f"{pair.original_sha256}.{pair.silver_sha256}.json"
    if event_path.resolve() == service.manifest_path.resolve():
        raise ValueError("Completion evidence must use a separate path from the admission manifest")

    run = service.run()
    matched = [item for item in run.files if item.source == pair.silver_path]
    if len(matched) != 1 or matched[0].status != "accepted" or matched[0].source_sha256 != pair.silver_sha256:
        return run, None

    manifest_bytes = run.manifest_path.read_bytes()
    if (
        accepted_silver_row(manifest_bytes, pair) is None
        or sha256_file(Path(pair.original_path)) != pair.original_sha256
        or sha256_file(Path(pair.silver_path)) != pair.silver_sha256
    ):
        return run, None

    try:
        return run, _read_completion(event_path, pair)
    except FileNotFoundError:
        pass

    digest = sha256(manifest_bytes).hexdigest()
    _publish_once(event_dir / "manifests" / f"{digest}.json", manifest_bytes)
    read_archived_admission_manifest(event_dir, digest)

    now = clock() if clock is not None else datetime.now(timezone.utc)
    if now.utcoffset() is None:
        raise ValueError("Admission completion clock must be timezone-aware")
    completed = now.astimezone(timezone.utc)
    event = AdmissionCompletion(pair.original_sha256, pair.silver_sha256, completed, digest)
    payload = {
        "contract": "generation-admission-completion.v1",
        "original_sha256": event.original_sha256,
        "silver_sha256": event.silver_sha256,
        "validated_and_admitted_at": completed.isoformat(),
        "admission_manifest_sha256": digest,
    }

    if not _publish_once(event_path, (json.dumps(payload) + "\n").encode("utf-8")):
        return run, _read_completion(event_path, pair)
    return run, event
