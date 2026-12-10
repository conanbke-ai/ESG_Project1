"""Data-only fixed-period coverage report extracted from the observed-data branch."""
from __future__ import annotations

import re
from pathlib import Path

import numpy as np
import pandas as pd

from solar_forecast.evaluation.temporal import TemporalBoundaries, TemporalSplitter


def fixed_boundaries(
    train_end: str, validation_end: str, calibration_end: str, test_end: str, gap_hours: int,
) -> tuple[TemporalBoundaries, pd.Timestamp]:
    if type(gap_hours) is not int or gap_hours < 0:
        raise ValueError("gap_hours must be a non-negative integer")
    dates = []
    for value in (train_end, validation_end, calibration_end, test_end):
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}[T ]\d{2}:00(?::00)?", value):
            raise ValueError("Split endpoints must be explicit naive KST hours, e.g. 2025-01-01T23:00")
        dates.append(pd.Timestamp(value))
    gap = pd.Timedelta(hours=gap_hours)
    if any(right <= left + gap for left, right in zip(dates, dates[1:])):
        raise ValueError("Split endpoints must leave a non-empty interval after each purge gap")
    return TemporalBoundaries(*dates[:3], gap_hours), dates[-1]


SPLIT_AUDIT_CONTRACT = "solar-temporal-split-audit.v1"
SPLIT_NAMES = ("train", "validation", "calibration", "test")
SEASONS = {12: "winter", 1: "winter", 2: "winter", 3: "spring", 4: "spring", 5: "spring",
           6: "summer", 7: "summer", 8: "summer", 9: "autumn", 10: "autumn", 11: "autumn"}


def _coverage(frame: pd.DataFrame) -> dict:
    return {
        "rows": len(frame),
        "plants": int(frame["plant_id"].nunique()),
        "start": frame["timestamp"].min().isoformat() if len(frame) else None,
        "end": frame["timestamp"].max().isoformat() if len(frame) else None,
        "months": sorted(frame["timestamp"].dt.strftime("%Y-%m").unique().tolist()),
        "seasons": sorted(frame["timestamp"].dt.month.map(SEASONS).unique().tolist()),
    }


def audit_temporal_frame(frame: pd.DataFrame, boundaries: TemporalBoundaries, test_end: pd.Timestamp) -> dict:
    """Describe target-row coverage, not model accuracy or complete input windows.

    All historical rows remain available to later model window builders. Purge
    rows and rows beyond test_end are excluded only from partition scoring here.
    """
    required = {"timestamp", "plant_id", "generation_mwh", "quality_train_eligible"}
    if missing := required - set(frame.columns):
        raise ValueError(f"Split audit requires Gold columns: {sorted(missing)}")
    source = frame.copy()
    stamps = source["timestamp"].astype("string")
    # Parse only the documented naive hourly KST format; never localize or shift.
    expected = stamps.str.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:00(?::00)?)?", na=False)
    source["timestamp"] = pd.to_datetime(stamps.where(expected), format="mixed", errors="coerce")
    quality = source["quality_train_eligible"].astype(str).str.strip().str.lower().isin(["true", "1", "yes"])
    target_valid = np.isfinite(pd.to_numeric(source["generation_mwh"], errors="coerce"))
    identity_valid = source["plant_id"].notna() & source["plant_id"].astype(str).str.strip().ne("")
    time_valid = source["timestamp"].notna()
    eligible = source.loc[quality & target_valid & identity_valid & time_valid].copy()
    if eligible.empty:
        raise ValueError("No eligible observed target rows remain for a split audit")
    eligible["plant_id"] = eligible["plant_id"].astype(str)
    if eligible.duplicated(["plant_id", "timestamp"]).any():
        raise ValueError("Duplicate eligible plant-hour keys must be resolved before split auditing")
    labels = TemporalSplitter().labels(eligible["timestamp"], boundaries)
    beyond_end = eligible["timestamp"].gt(test_end)
    labels = labels.mask(beyond_end)
    eligible["split"] = labels
    train_plants = set(eligible.loc[labels.eq("train"), "plant_id"])
    in_partitions = eligible.loc[labels.notna()].copy()
    in_partitions["month"] = in_partitions["timestamp"].dt.strftime("%Y-%m")
    in_partitions["season"] = in_partitions["timestamp"].dt.month.map(SEASONS)
    summaries = {}
    for name in SPLIT_NAMES:
        partition = eligible.loc[labels.eq(name)]
        cold = partition.loc[~partition["plant_id"].isin(train_plants)]
        summaries[name] = {**_coverage(partition), "rows_without_train_history": len(cold),
                           "plants_without_train_history": sorted(cold["plant_id"].unique().tolist())}

    per_plant = []
    for plant_id, plant in eligible.groupby("plant_id", observed=True, sort=True):
        identity = {"plant_id": plant_id, "has_train_history": plant_id in train_plants}
        for field in ("plant", "region"):
            if field in plant:
                identity[field] = str(plant[field].iloc[0])
        for name in SPLIT_NAMES:
            per_plant.append({**identity, "split": name, **_coverage(plant.loc[plant["split"].eq(name)])})

    def grouped_coverage(keys: list[str]) -> list[dict]:
        records = []
        for names, group in in_partitions.groupby(keys, observed=True, sort=True):
            names = names if isinstance(names, tuple) else (names,)
            records.append({**dict(zip(keys, names)), **_coverage(group)})
        return records

    warnings = [f"empty_partition:{name}" for name, summary in summaries.items() if not summary["rows"]]
    warnings.extend(f"no_train_history:{name}" for name in SPLIT_NAMES[1:] if summaries[name]["rows_without_train_history"])
    return {
        "contract": SPLIT_AUDIT_CONTRACT,
        "scope": "data_only_eligible_observed_target_rows_before_horizon_lookback_and_feature_gates",
        "prediction_or_training_performed": False,
        "timestamp_convention": "timezone_naive_KST_hourly_rows_inclusive_explicit_end_hour",
        "split_mode": "fixed_observed_audit_only",
        "boundaries": {**boundaries.to_dict(), "test_end": test_end.isoformat()},
        "population": {
            "input_rows": len(source), "eligible_observed_rows": len(eligible),
            "excluded_rows": len(source) - len(eligible),
            "exclusion_reason_counts_may_overlap": {
                "quality_not_eligible": int((~quality).sum()), "non_finite_target": int((~target_valid).sum()),
                "invalid_timestamp": int((~time_valid).sum()), "missing_plant_id": int((~identity_valid).sum()),
            },
            "assigned_rows": len(in_partitions),
            "purge_gap_rows": int((labels.isna() & ~beyond_end).sum()),
            "after_test_end_rows": int(beyond_end.sum()),
        },
        "splits": summaries,
        "per_plant": per_plant,
        "per_month": grouped_coverage(["split", "month"]),
        "per_season": grouped_coverage(["split", "season"]),
        "per_plant_month": grouped_coverage(["split", "plant_id", "month"]),
        "per_plant_season": grouped_coverage(["split", "plant_id", "season"]),
        "warnings": warnings,
        "limitations": [
            "Counts are observed eligible target rows; final model sample counts may be lower after exact-time history and feature checks.",
            "Has Train history means at least one eligible Train row, not sufficient seasonal coverage or model readiness.",
            "Historical observation timestamps do not prove when providers published those observations.",
            "Rows excluded by the purge gap may still be legitimate past context for a later forecast; this audit never rewrites the dataset.",
        ],
    }


def audit_observed_csv(source: Path, boundaries: TemporalBoundaries, test_end: pd.Timestamp) -> dict:
    if not source.is_file() or not source.name.lower().endswith((".csv", ".csv.gz")):
        raise ValueError("An existing Gold CSV or CSV.GZ file is required")
    columns = ["timestamp", "plant_id", "energy_source", "generation_mwh", "quality_train_eligible"]
    frame = pd.read_csv(source, usecols=columns, dtype={"plant_id": "string"})
    solar = frame.loc[frame["energy_source"].eq("solar")]
    report = audit_temporal_frame(solar, boundaries, test_end)
    return {
        **report,
        "source": str(source),
        "scanned_csv_rows": len(frame),
        "non_solar_rows": len(frame) - len(solar),
    }
