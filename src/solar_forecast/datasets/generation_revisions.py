"""Select a generation revision using explicit validation and admission evidence."""

from collections.abc import Iterable
from dataclasses import dataclass
from datetime import datetime, timezone


@dataclass(frozen=True)
class GenerationRevision:
    revision_id: str
    plant_id: str
    timestamp: datetime
    generation_mwh: float
    validated_and_admitted_at: datetime | None


@dataclass(frozen=True)
class GenerationRevisionSelection:
    revision: GenerationRevision | None
    missing_validation_admission_time: tuple[str, ...]


def _to_utc(value: datetime, name: str) -> datetime:
    if value.utcoffset() is None:
        raise ValueError(f"{name} must be timezone-aware")
    return value.astimezone(timezone.utc)


def select_generation_revision(
    revisions: Iterable[GenerationRevision], *, forecast_cutoff: datetime,
) -> GenerationRevisionSelection:
    """Select for one (plant_id, timestamp), strictly before the forecast cutoff.

    The observation timestamp is a key. Only explicit validation and admission
    completion establishes eligibility. Reject ties at the latest eligible instant.
    """

    cutoff_utc = _to_utc(forecast_cutoff, "forecast_cutoff")
    observation = None
    missing = []
    eligible = []
    for revision in revisions:
        key = (revision.plant_id, revision.timestamp)
        if observation is None:
            observation = key
        elif observation != key:
            raise ValueError("Revisions must refer to one (plant_id, timestamp) observation")

        admitted_at = revision.validated_and_admitted_at
        if admitted_at is None:
            missing.append(revision.revision_id)
            continue
        admitted_utc = _to_utc(admitted_at, f"validated_and_admitted_at for {revision.revision_id}")
        if admitted_utc < cutoff_utc:
            eligible.append((admitted_utc, revision))

    selected = None
    if eligible:
        latest_utc = max(admitted_utc for admitted_utc, _ in eligible)
        latest = [revision for admitted_utc, revision in eligible if admitted_utc == latest_utc]
        if len(latest) != 1:
            revision_ids = ", ".join(sorted(revision.revision_id for revision in latest))
            raise ValueError(f"Tied latest validation and admission time: {revision_ids}")
        selected = latest[0]

    return GenerationRevisionSelection(selected, tuple(sorted(missing)))
