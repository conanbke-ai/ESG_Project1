from __future__ import annotations

import json

import pandas as pd
import pytest

from solar_forecast.collectors.metadata import PlantMetadataCatalog
from solar_forecast.features import LegacyModelDatasetBuilder
from solar_forecast.features.service import NationwideModelDatasetBuilder


@pytest.fixture
def fixture(tmp_path):
    dates = pd.date_range("2025-01-01", periods=48, freq="h")
    weather = tmp_path / "weather"
    weather.mkdir()
    pd.DataFrame(
        {
            "지점": 108, "지점명": "합성 지점", "일시": dates,
            "기온(°C)": 5, "강수량(mm)": 0, "풍속(m/s)": 2,
            "습도(%)": 50, "일조(hr)": 0.1, "일사(MJ/m2)": 0.5,
            "전운량(10분위)": 3, "중하층운량(10분위)": 2,
        }
    ).to_csv(weather / "OBS_ASOS_TIM_2025.csv", index=False)
    pd.DataFrame(
        [{"지점": 108, "위도": 37.5, "경도": 127.0, "노장해발고도(m)": 26}]
    ).to_csv(weather / "META_관측지점정보.csv", index=False)
    source = tmp_path / "retained_legacy.csv"
    pd.DataFrame(
        {
            "일시": dates, "발전구분": "합성태양광", "지역": "서울",
            "지점번호": 108, "합산발전량(MWh)": [float(8 <= n.hour <= 17) for n in dates],
        }
    ).to_csv(source, index=False)
    return weather, source, tmp_path / "output" / "model_ready.csv"


def test_old_constructor_still_saves_manifest_and_partitions(fixture):
    weather, source, output = fixture
    assert LegacyModelDatasetBuilder is NationwideModelDatasetBuilder
    result = NationwideModelDatasetBuilder(weather, PlantMetadataCatalog([])).build(source, output)
    assert result.rows == 48 and result.plants == 1
    assert output.is_file()
    manifest = json.loads(result.manifest_path.read_text(encoding="utf-8"))
    assert manifest["rows"] == 48 and manifest["dataset"] == str(output)
    assert manifest["partitioned_dataset"]["files"][0]["rows"] == 48
    assert not result.manifest_path.with_suffix(".json.tmp").exists()


def test_injected_writer_gets_existing_path_and_data_without_default_disk_write(fixture):
    weather, source, output = fixture
    calls = []

    def in_memory_writer(path, payload):
        calls.append((path, payload))
        return path

    builder = NationwideModelDatasetBuilder(weather, PlantMetadataCatalog([]), manifest_writer=in_memory_writer)
    result = builder.build(source, output)
    assert len(calls) == 1
    path, payload = calls[0]
    assert path == result.manifest_path and path.name == "model_ready_manifest.json"
    assert payload["rows"] == result.rows == 48
    assert payload["plants"] == result.plants == 1
    assert not path.exists()
    assert output.is_file()


def test_injected_writer_failure_is_not_silently_replaced(fixture):
    weather, source, output = fixture

    def refused(path, payload):
        raise OSError("fixture refused manifest write")

    builder = NationwideModelDatasetBuilder(weather, PlantMetadataCatalog([]), manifest_writer=refused)
    with pytest.raises(OSError, match="fixture refused"):
        builder.build(source, output)
    assert not output.with_name("model_ready_manifest.json").exists()
