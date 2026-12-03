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
        (
            "collectors.archive",
            "datasets.archive_standardizer",
            "HistoricalGenerationStandardizationService",
        ),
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


@pytest.mark.parametrize(
    "first_import",
    [
        "from solar_forecast.collectors import HistoricalGenerationStandardizationService",
        "from solar_forecast.collectors import *",
        "from solar_forecast.datasets.archive_standardizer import HistoricalGenerationStandardizationService",
    ],
)
def test_collectors_archive_package_exports(first_import):
    source = """
import sys

namespace = {}
exec(sys.argv[1], namespace)
from solar_forecast.datasets.archive_standardizer import HistoricalGenerationStandardizationService
from solar_forecast import collectors

assert namespace["HistoricalGenerationStandardizationService"] is HistoricalGenerationStandardizationService
assert collectors.HistoricalGenerationStandardizationService is HistoricalGenerationStandardizationService
assert not hasattr(collectors, "_missing_test_export")
from solar_forecast.preparation import HistoricalGenerationStandardizationService as preparation_service
assert preparation_service is HistoricalGenerationStandardizationService
"""
    subprocess.run([sys.executable, "-B", "-c", source, first_import], check=True)
