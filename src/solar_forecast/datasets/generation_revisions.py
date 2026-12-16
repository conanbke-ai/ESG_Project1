"""Select a generation revision using explicit validation and admission evidence."""

from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from datetime import datetime, timezone


@dataclass(frozen=True)
class GenerationObservationKey:
    timestamp: datetime
    company: str
    plant: str
    energy_source: str


@dataclass(frozen=True)
class GenerationRevision:
    revision_id: str
    plant_id: str
    timestamp: datetime
    generation_mwh: float
    validated_and_admitted_at: datetime | None
    company: str | None = field(default=None, kw_only=True)
    plant: str | None = field(default=None, kw_only=True)
    energy_source: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class GenerationRevisionSelection:
    revision: GenerationRevision | None
    missing_validation_admission_time: tuple[str, ...]


def _to_utc(value: datetime, name: str) -> datetime:
    if value.utcoffset() is None:
        raise ValueError(f"{name} must be timezone-aware")
    return value.astimezone(timezone.utc)


def _observation_key(revision: GenerationRevision) -> GenerationObservationKey:
    missing = [
        name for name in ("company", "plant", "energy_source")
        if not isinstance(value := getattr(revision, name), str) or not value.strip()
    ]
    if not isinstance(revision.timestamp, datetime) or revision.timestamp != revision.timestamp:
        missing.append("timestamp")
    if missing:
        raise ValueError(
            f"Revision {revision.revision_id} requires a complete observation key: "
            f"{', '.join(missing)}"
        )
    return GenerationObservationKey(
        revision.timestamp, revision.company, revision.plant, revision.energy_source,
    )


def _approved_observation_key(
    revision: GenerationRevision,
    approved_observations: Mapping[GenerationObservationKey, str],
) -> GenerationObservationKey:
    key = _observation_key(revision)
    for name in ("company", "plant", "energy_source"):
        value = getattr(key, name)
        if value != value.strip():
            raise ValueError(f"Revision {revision.revision_id} has surrounding whitespace in {name}")
    if key not in approved_observations:
        raise ValueError(f"Revision {revision.revision_id} has an unapproved observation key: {key!r}")
    expected_plant_id = approved_observations[key]
    if (not isinstance(expected_plant_id, str) or not expected_plant_id
            or expected_plant_id != expected_plant_id.strip()):
        raise ValueError(f"Invalid approved plant_id for observation key: {key!r}")
    if revision.plant_id != expected_plant_id:
        raise ValueError(f"Revision {revision.revision_id} plant_id conflicts with approved observation")
    return key


def select_generation_revision(
    revisions: Iterable[GenerationRevision],
    *,
    forecast_cutoff: datetime,
    approved_observations: Mapping[GenerationObservationKey, str],
) -> GenerationRevisionSelection:
    """Select for a single full observation key, strictly before the cutoff.

    The caller supplies approved canonical keys and their plant IDs independently
    of these revisions. Only explicit validation and admission completion
    establishes time eligibility. Reject ties at the latest eligible instant.
    """

    cutoff_utc = _to_utc(forecast_cutoff, "forecast_cutoff")
    observation = None
    missing = []
    eligible = []
    for revision in revisions:
        key = _approved_observation_key(revision, approved_observations)
        if observation is None:
            observation = key
        elif observation != key:
            raise ValueError("Revisions must refer to one full observation key and plant_id")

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


def select_generation_revisions_by_observation(
    revisions: Iterable[GenerationRevision],
    *,
    forecast_cutoff: datetime,
    approved_observations: Mapping[GenerationObservationKey, str],
) -> dict[GenerationObservationKey, GenerationRevisionSelection]:
    """Select independently for each Gold source grouping key.

    Validate exact keys and plant IDs against the caller's approved mapping
    before selecting any group. The Gold writer still owns the downstream
    (timestamp, plant_id) collision check.
    """

    cutoff = _to_utc(forecast_cutoff, "forecast_cutoff")
    groups: dict[GenerationObservationKey, list[GenerationRevision]] = {}
    for revision in revisions:
        key = _approved_observation_key(revision, approved_observations)
        groups.setdefault(key, []).append(revision)
    return {
        key: select_generation_revision(
            group, forecast_cutoff=cutoff, approved_observations=approved_observations,
        )
        for key, group in groups.items()
    }
