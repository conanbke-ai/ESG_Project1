from dataclasses import replace
from datetime import datetime, timedelta, timezone

import pandas as pd
import pytest

from solar_forecast.datasets.generation_revisions import (
    GenerationObservationKey,
    GenerationRevision,
    select_generation_revision,
    select_generation_revisions_by_observation,
)


OBSERVED = datetime(2025, 1, 1, 10)
APPROVED = {
    GenerationObservationKey(OBSERVED, "synthetic", "plant", "solar"): "synthetic:plant",
    GenerationObservationKey(OBSERVED, "synthetic", "plant", "wind"): "synthetic:plant",
    GenerationObservationKey(OBSERVED, "other", "plant", "solar"): "other:plant",
    GenerationObservationKey(OBSERVED + timedelta(hours=1), "synthetic", "plant", "solar"): "synthetic:plant",
}
FIRST = datetime(2025, 1, 2, 0, tzinfo=timezone.utc)
LATER = FIRST + timedelta(days=1)
OLD = GenerationRevision(
    "first", "synthetic:plant", OBSERVED, 1.0, FIRST,
    company="synthetic", plant="plant", energy_source="solar",
)
NEW = replace(OLD, revision_id="corrected", generation_mwh=2.0, validated_and_admitted_at=LATER)


@pytest.mark.parametrize("revisions", [(OLD, NEW), (NEW, OLD)])
def test_revision_depends_on_forecast_cutoff_and_not_input_order(revisions):
    past = select_generation_revision(
        revisions,
        approved_observations=APPROVED,
        forecast_cutoff=FIRST + timedelta(hours=1),
    )
    future = select_generation_revision(
        revisions,
        approved_observations=APPROVED,
        forecast_cutoff=LATER + timedelta(hours=1),
    )

    assert past.revision == OLD and past.revision.generation_mwh == 1.0
    assert future.revision == NEW and future.revision.generation_mwh == 2.0


def test_missing_admission_evidence_is_reported_without_selecting_the_revision():
    undated = replace(NEW, validated_and_admitted_at=None)
    result = select_generation_revision(
        [undated, OLD],
        approved_observations=APPROVED,
        forecast_cutoff=LATER + timedelta(days=1),
    )

    assert result.revision == OLD
    assert result.missing_validation_admission_time == ("corrected",)

    no_eligible_revision = select_generation_revision(
        [undated, NEW],
        approved_observations=APPROVED,
        forecast_cutoff=LATER,
    )
    assert no_eligible_revision.revision is None
    assert no_eligible_revision.missing_validation_admission_time == ("corrected",)


def test_acceptance_at_cutoff_is_excluded_using_the_same_instant_across_zones():
    kst = timezone(timedelta(hours=9))
    result = select_generation_revision(
        [OLD, NEW],
        approved_observations=APPROVED,
        forecast_cutoff=LATER.astimezone(kst),
    )

    assert result.revision == OLD


@pytest.mark.parametrize("naive_field", ["forecast_cutoff", "validated_and_admitted_at"])
def test_naive_decision_times_are_rejected(naive_field):
    cutoff = LATER
    revision = OLD
    if naive_field == "forecast_cutoff":
        cutoff = cutoff.replace(tzinfo=None)
    else:
        revision = replace(OLD, validated_and_admitted_at=FIRST.replace(tzinfo=None))

    with pytest.raises(ValueError, match=naive_field + ".*timezone-aware"):
        select_generation_revision([revision], approved_observations=APPROVED, forecast_cutoff=cutoff)


def test_equal_admission_instants_with_different_revisions_are_rejected():
    kst = timezone(timedelta(hours=9))
    tied = replace(NEW, validated_and_admitted_at=FIRST.astimezone(kst))

    with pytest.raises(ValueError, match="Tied latest.*corrected.*first"):
        select_generation_revision([OLD, tied], approved_observations=APPROVED, forecast_cutoff=LATER)


def test_revisions_for_different_observations_are_rejected():
    other = replace(NEW, timestamp=OBSERVED + timedelta(hours=1))

    with pytest.raises(ValueError, match="one .* observation"):
        select_generation_revision([OLD, other], approved_observations=APPROVED, forecast_cutoff=LATER)



def test_full_observation_key_groups_solar_and_wind_without_changing_plant_id():
    wind = replace(OLD, revision_id="wind", energy_source="wind", generation_mwh=3.0)
    other_company = replace(
        OLD, revision_id="other", company="other", plant_id="other:plant", generation_mwh=4.0,
    )
    revisions = [wind, NEW, other_company, OLD]
    for cutoff, solar_value in [(LATER, 1.0), (LATER + timedelta(hours=1), 2.0)]:
        results = select_generation_revisions_by_observation(
            revisions,
            approved_observations=APPROVED,
            forecast_cutoff=cutoff,
        )
        assert {key: value.revision.generation_mwh for key, value in results.items()} == {
            GenerationObservationKey(OBSERVED, "synthetic", "plant", "solar"): solar_value,
            GenerationObservationKey(OBSERVED, "synthetic", "plant", "wind"): 3.0,
            GenerationObservationKey(OBSERVED, "other", "plant", "solar"): 4.0,
        }
        assert [value.revision.plant_id for key, value in results.items() if key.company == "synthetic"] == [
            OLD.plant_id, OLD.plant_id,
        ]


def test_full_observation_key_rejects_mixed_energies_in_direct_selection():
    wind = replace(NEW, energy_source="wind")
    with pytest.raises(ValueError, match="one full observation key"):
        select_generation_revision(
            [OLD, wind],
            approved_observations=APPROVED,
            forecast_cutoff=LATER + timedelta(hours=1),
        )


@pytest.mark.parametrize(("field", "value"), [("energy_source", None), ("timestamp", pd.NaT)])
def test_full_observation_key_rejects_missing_fields_before_selection(field, value):
    missing = replace(NEW, **{field: value})
    with pytest.raises(ValueError, match=f"complete observation key: {field}"):
        select_generation_revisions_by_observation(
            [OLD, missing],
            approved_observations=APPROVED,
            forecast_cutoff=LATER,
        )


def test_selectors_reject_revisions_outside_approved_observations():
    cutoff = LATER + timedelta(hours=1)
    invalid_revisions = (
        (replace(NEW, energy_source="solar "), "surrounding whitespace in energy_source"),
        (replace(NEW, energy_source="sloar"), "unapproved observation key"),
        (replace(NEW, timestamp=OBSERVED + timedelta(hours=2)), "unapproved observation key"),
        (replace(NEW, plant_id="wrong:plant"), "plant_id conflicts"),
    )
    for select in (select_generation_revision, select_generation_revisions_by_observation):
        for invalid, reason in invalid_revisions:
            with pytest.raises(ValueError, match=reason):
                select([OLD, invalid], forecast_cutoff=cutoff, approved_observations=APPROVED)
