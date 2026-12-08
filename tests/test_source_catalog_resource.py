import json
from importlib.resources import files

from solar_forecast.collectors.config import load_source_catalog


def test_source_catalog_reads_packaged_resource_outside_project(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    stored = files("solar_forecast").joinpath("resources", "sources.json")
    expected = json.loads(stored.read_text(encoding="utf-8"))
    assert {"koen", "kospo", "ewp", "iwest", "kma"} <= expected.keys()
    assert load_source_catalog() == expected
