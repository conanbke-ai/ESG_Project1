from hashlib import sha256
import json
import subprocess
import sys

import pandas as pd
import pytest

from solar_forecast.evaluation.observed_split_audit import (
    audit_temporal_frame,
    fixed_boundaries,
)


DATES = ("2025-01-01T02:00", "2025-01-01T05:00", "2025-01-01T08:00", "2025-01-01T11:00")


def _input():
    frame = pd.DataFrame({
        "plant_id": ["001"] * 13,
        "timestamp": pd.date_range("2025-01-01", periods=13, freq="h"),
        "generation_mwh": 1.0,
        "energy_source": "solar",
        "quality_train_eligible": True,
    })
    return pd.concat([
        frame,
        frame.iloc[[10]].assign(plant_id="002"),
        frame.iloc[[10]].assign(plant_id="hydro", energy_source="hydro"),
        frame.iloc[[10]].assign(plant_id="quality", quality_train_eligible=False),
    ], ignore_index=True)


def test_actual_cli_reads_existing_csv_only(tmp_path):
    path = tmp_path / "synthetic.csv"
    _input().to_csv(path, index=False)
    before = sha256(path.read_bytes()).digest(), path.stat().st_mtime_ns
    cmd = [sys.executable, "-m", "solar_forecast.cli", "audit-observed-splits",
           "--data", str(path), "--gap-hours", "1"]
    for name, value in zip(("train", "validation", "calibration", "test"), DATES):
        cmd.extend((f"--{name}-end", value))
    result = subprocess.run(cmd, check=True, capture_output=True, text=True)
    report = json.loads(result.stdout)
    assert report["scanned_csv_rows"] == 16
    assert report["non_solar_rows"] == 1
    population = report["population"]
    assert [population[k] for k in ("input_rows","eligible_observed_rows","excluded_rows",
                                    "assigned_rows","purge_gap_rows","after_test_end_rows")] == [15,14,1,10,3,1]
    assert {key: value["rows"] for key,value in report["splits"].items()} == {
        "train": 3, "validation": 2, "calibration": 2, "test": 3,
    }
    assert report["splits"]["test"]["plants_without_train_history"] == ["002"]
    assert any(x["plant_id"] == "001" for x in report["per_plant"])
    assert report["prediction_or_training_performed"] is False
    assert (sha256(path.read_bytes()).digest(), path.stat().st_mtime_ns) == before
    assert list(tmp_path.iterdir()) == [path]


def test_fixed_dates_do_not_move_when_future_rows_are_appended():
    source = _input().query("energy_source == 'solar'")
    b, end = fixed_boundaries(*DATES, 1)
    first = audit_temporal_frame(source, b, end)
    later = audit_temporal_frame(pd.concat([source, source.iloc[[0]].assign(timestamp="2027-01-01")],
                                         ignore_index=True), b, end)
    assert first["boundaries"] == later["boundaries"]
    assert first["splits"] == later["splits"]
    assert later["population"]["after_test_end_rows"] == first["population"]["after_test_end_rows"] + 1


def test_duplicate_eligible_keys_are_not_silently_counted_twice():
    source = _input().iloc[:13]
    with pytest.raises(ValueError, match="Duplicate"):
        audit_temporal_frame(pd.concat([source, source.iloc[[0]]], ignore_index=True), *fixed_boundaries(*DATES, 1))


@pytest.mark.parametrize("stamp", ["2025-01-01", "2025-01-01T02:00+09:00", "2025-01-01T02:30"])
def test_cutoffs_require_explicit_naive_hours(stamp):
    with pytest.raises(ValueError, match="explicit naive KST"):
        fixed_boundaries(stamp, *DATES[1:], 1)


def test_empty_interval_warns_instead_of_claiming_training_readiness():
    source = _input().iloc[:3]
    result = audit_temporal_frame(source, *fixed_boundaries(*DATES, 1))
    assert "empty_partition:test" in result["warnings"]



def test_offsets_and_nonhourly_values_cannot_shift_historical_rows():
    frame = _input().iloc[:13].copy()
    frame["timestamp"] = frame["timestamp"].astype(str)
    frame.loc[1, "timestamp"] = "2025-01-01T01:00:00+09:00"
    frame.loc[2, "timestamp"] = "2025-01-01T02:30:00"
    report = audit_temporal_frame(frame, *fixed_boundaries(*DATES, 1))
    assert report["population"]["exclusion_reason_counts_may_overlap"]["invalid_timestamp"] == 2
    assert report["splits"]["train"]["rows"] == 1
