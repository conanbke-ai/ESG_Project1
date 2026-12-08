"""소스만 이동한 수집 보조 모듈의 기존 계약을 확인한다."""
import json
from datetime import date
from unittest.mock import patch

from solar_forecast.collectors import download_naming, naming
from solar_forecast.collectors.config import CollectionConfig
from solar_forecast.collectors.generation import DataGoDatasetSpec, DataGoFileCollector
from solar_forecast.collectors.service import CollectionService
from solar_forecast.infrastructure import error_report, error_reporting


def test_old_imports_resolve_to_same_implementation():
    assert naming.SolarDownloadName is download_naming.SolarDownloadName
    assert naming.build_solar_download_filename is download_naming.build_solar_download_filename
    assert naming.is_canonical_solar_download_name is download_naming.is_canonical_solar_download_name
    assert error_report.write_error_report is error_reporting.write_error_report


def test_failed_collection_keeps_log_channel_stage_and_run_manifest(tmp_path, caplog):
    raw = tmp_path / "raw"
    config = CollectionConfig(date(2025, 1, 1), date(2025, 1, 1), sources=("kospo",), output_dir=raw)
    source = dict.fromkeys(
        ("dataset_id", "detail_id", "organization", "detail_name",
         "dataset_page", "download_url", "attachment_id", "order_number", "page_code"),
        "fixture",
    )
    catalog = dict.fromkeys(("kospo", "ewp", "iwest"), source)
    with patch("solar_forecast.collectors.service.load_local_env"), patch(
        "solar_forecast.collectors.service.load_source_catalog", return_value=catalog
    ), patch("solar_forecast.collectors.service.DataGoFileCollector") as collector:
        collector.return_value.collect.side_effect = OSError("가상 파일 읽기 실패")
        result, = CollectionService(config).run()

    assert result.status == "failed"
    manifest_path, = (raw / "runs").glob("*/collection_manifest.json")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    assert manifest["file_artifacts"] == []
    assert manifest["results"][0]["status"] == "failed"
    report = manifest_path.parent / "kospo" / "error.log"
    header, traceback_text = report.read_text(encoding="utf-8").split("\n\nTRACEBACK\n", 1)
    assert json.loads(header)["stage"] == "collection:kospo"
    assert "가상 파일 읽기 실패" in traceback_text
    assert [(r.name, r.levelname) for r in caplog.records] == [
        ("solar_forecast.infrastructure.error_report", "ERROR"),
    ]
    assert result.message == "가상 파일 읽기 실패"


def test_existing_official_csv_keeps_filename_and_bytes_without_network(tmp_path):
    day = date(2025, 2, 28)
    cfg = CollectionConfig(day, day, output_dir=tmp_path, download_date=day)
    spec = DataGoDatasetSpec("kospo", "fixture", "fixture", "한국남부발전(주)", "남제주소내")
    path = tmp_path / "kospo" / "한국남부발전(주)_[남제주소내] 태양광발전실적_20250228.csv"
    path.parent.mkdir()
    original = "발전소\n남제주\n".encode("cp949")
    path.write_bytes(original)
    with patch("solar_forecast.collectors.generation.requests.Session") as session:
        result = DataGoFileCollector(spec, cfg).collect()
    session.assert_not_called()
    assert result.status == "cached"
    assert result.files == [path]
    assert result.rows == 1
    assert path.read_bytes() == original
