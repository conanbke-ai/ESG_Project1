"""Lock old and new import paths to one implementation."""

import importlib
import subprocess
import sys

import pytest


@pytest.mark.parametrize(
    ("old_path", "new_path", "symbol"),
    [
        ("collectors.metadata", "collectors.plant_metadata", "PlantMetadataCatalog"),
        ("artifacts.manifest", "infrastructure.artifact_store", "write_json_atomic"),
    ],
)
@pytest.mark.parametrize("new_first", [False, True])
def test_moved_module_import_identity(old_path, new_path, symbol, new_first):
    first, second = (new_path, old_path) if new_first else (old_path, new_path)
    source = """
import importlib
import sys

first, second, symbol = sys.argv[1:]
a = importlib.import_module("solar_forecast." + first)
b = importlib.import_module("solar_forecast." + second)
assert a is b
assert getattr(a, symbol) is getattr(b, symbol)
"""
    subprocess.run([sys.executable, "-B", "-c", source, first, second, symbol], check=True)


def test_unchanged_archive_entry_point_uses_moved_code(tmp_path):
    archive = importlib.import_module("solar_forecast.collectors.archive")
    metadata = importlib.import_module("solar_forecast.collectors.plant_metadata")
    storage = importlib.import_module("solar_forecast.infrastructure.artifact_store")
    assert archive.PlantMetadataCatalog is metadata.PlantMetadataCatalog
    assert archive.sha256_file is storage.sha256_file
    assert archive.write_json_atomic is storage.write_json_atomic

    path = tmp_path / "result.json"
    archive.write_json_atomic(path, {"status": "ok"})
    assert '"status": "ok"' in path.read_text(encoding="utf-8")
    assert archive.sha256_file(path) == storage.sha256_file(path)
