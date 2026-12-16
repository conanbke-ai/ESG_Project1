from dataclasses import replace
from datetime import datetime, timedelta, timezone

import pytest

from solar_forecast.datasets.generation_revisions import (
    GenerationRevision,
    select_generation_revision,
)


OBSERVED = datetime(2025, 1, 1, 10)
FIRST = datetime(2025, 1, 2, 0, tzinfo=timezone.utc)
LATER = FIRST + timedelta(days=1)
OLD = GenerationRevision("first", "synthetic:plant", OBSERVED, 1.0, FIRST)
NEW = GenerationRevision("corrected", OLD.plant_id, OBSERVED, 2.0, LATER)


@pytest.mark.parametrize("revisions", [(OLD, NEW), (NEW, OLD)])
def test_revision_depends_on_forecast_cutoff_and_not_input_order(revisions):
    past = select_generation_revision(revisions, forecast_cutoff=FIRST + timedelta(hours=1))
    future = select_generation_revision(revisions, forecast_cutoff=LATER + timedelta(hours=1))

    assert past.revision == OLD and past.revision.generation_mwh == 1.0
    assert future.revision == NEW and future.revision.generation_mwh == 2.0


def test_missing_admission_evidence_is_reported_without_selecting_the_revision():
    undated = replace(NEW, validated_and_admitted_at=None)
    result = select_generation_revision([undated, OLD], forecast_cutoff=LATER + timedelta(days=1))

    assert result.revision == OLD
    assert result.missing_validation_admission_time == ("corrected",)

    no_eligible_revision = select_generation_revision([undated, NEW], forecast_cutoff=LATER)
    assert no_eligible_revision.revision is None
    assert no_eligible_revision.missing_validation_admission_time == ("corrected",)


def test_acceptance_at_cutoff_is_excluded_using_the_same_instant_across_zones():
    kst = timezone(timedelta(hours=9))
    result = select_generation_revision([OLD, NEW], forecast_cutoff=LATER.astimezone(kst))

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
        select_generation_revision([revision], forecast_cutoff=cutoff)


def test_equal_admission_instants_with_different_revisions_are_rejected():
    kst = timezone(timedelta(hours=9))
    tied = replace(NEW, validated_and_admitted_at=FIRST.astimezone(kst))

    with pytest.raises(ValueError, match="Tied latest.*corrected.*first"):
        select_generation_revision([OLD, tied], forecast_cutoff=LATER)


def test_revisions_for_different_observations_are_rejected():
    other = replace(NEW, timestamp=OBSERVED + timedelta(hours=1))

    with pytest.raises(ValueError, match="one .* observation"):
        select_generation_revision([OLD, other], forecast_cutoff=LATER)
