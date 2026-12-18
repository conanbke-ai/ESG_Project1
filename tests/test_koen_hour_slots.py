import csv

import pandas as pd
import pytest

from solar_forecast.collectors import KoenGenerationNormalizer
from solar_forecast.datasets.generation_contract import GENERATION_COLUMNS


def write_source(path, hours, daily_values, unit="MWh"):
    with path.open("w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow([
            "발전구분", "호기", "일자",
            *(f"{hour}시 발전량({unit})" for hour in hours),
        ])
        for day, values in daily_values:
            writer.writerow(["synthetic", "1", day, *(values.get(hour) for hour in hours)])


@pytest.mark.parametrize("value_at_00", [7.5, None], ids=["populated", "blank"])
def test_koen_rejects_hour_00_before_dropping_blank_values(tmp_path, value_at_00):
    hours = [str(hour) for hour in range(1, 25)]
    hours[22] = "00"
    source = tmp_path / "invalid.csv"
    write_source(source, hours, [("2026-02-01", {"00": value_at_00, "24": 1.25})])

    with pytest.raises(ValueError, match="KOEN hourly slots 1 through 24 exactly once"):
        KoenGenerationNormalizer().read(source)


@pytest.mark.parametrize("layout", ["alias", "missing", "exact_duplicate"])
def test_koen_rejects_duplicate_or_missing_numeric_hour_slots(tmp_path, layout):
    hours = [str(hour) for hour in range(1, 25)]
    if layout == "alias":
        hours[22] = "01"
    elif layout == "missing":
        hours.pop(22)
    else:
        hours.append("1")  # The CSV reader suffixes a repeated literal header.

    source = tmp_path / "invalid.csv"
    write_source(source, hours, [("2026-02-01", {"24": 1.25})])

    with pytest.raises(ValueError, match="KOEN hourly slots 1 through 24 exactly once"):
        KoenGenerationNormalizer().read(source)


@pytest.mark.parametrize(
    ("unit", "late", "early"), [("MWh", 1.25, 7.5), ("KWh", 1250, 7500), ("MWh", 1250, 7500)],
    ids=["mwh", "kwh", "legacy-mwh-label"],
)
def test_koen_keeps_midnight_slots_zero_and_output_contract(tmp_path, unit, late, early):
    hours = ["01", *(str(hour) for hour in range(2, 25))]
    source = tmp_path / "synthetic.csv"
    destination = tmp_path / "silver" / "normalized.csv"
    write_source(
        source, hours,
        [("2026-01-31", {"01": 0, "24": late}), ("2026-02-01", {"01": early})],
        unit,
    )

    assert KoenGenerationNormalizer().write(source, destination) == destination
    frame = pd.read_csv(destination, encoding="utf-8-sig")
    assert frame.columns.tolist() == GENERATION_COLUMNS
    assert pd.to_datetime(frame["timestamp"]).tolist() == pd.to_datetime([
        "2026-01-31 00:00:00", "2026-01-31 23:00:00", "2026-02-01 00:00:00",
    ]).tolist()
    assert frame["generation_mwh"].tolist() == [0.0, 1.25, 7.5]
    assert frame["plant_id"].tolist() == ["koen:synthetic#1"] * 3
    assert frame["source_file"].tolist() == [source.name] * 3
