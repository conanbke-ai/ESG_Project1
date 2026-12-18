from datetime import date
from hashlib import sha256
import json

import pytest

from solar_forecast.collectors import CollectionConfig, CollectionService
from solar_forecast.collectors.contracts import MonthlyCollectionOutcome
from solar_forecast.collectors.koen_browser import KoenBrowserDownloader, YearDownloadResult


@pytest.mark.parametrize(("received", "statuses", "result", "rows"), [
    (["valid", "valid"], ["completed", "completed"], "downloaded", 48),
    (["valid"], ["completed"], "partial", 24),
    (["valid", "invalid"], ["completed", "failed"], "partial", 24),
    (["invalid", "valid"], ["failed", "completed"], "partial", 24),
    (["invalid"], ["failed"], "failed", 0),
    ([], [], "failed", 0),
])
def test_koen_records_received_files_without_mutating_originals(tmp_path, monkeypatch, received, statuses, result, rows):
    raw = tmp_path / "raw"
    raw.mkdir()
    files = []
    for index, shape in enumerate(received):
        source = raw / f"fixture-{index}.csv"
        day = ("2026-10-31", "2026-11-01")[index]
        if shape == "valid":
            header = ["일자", "발전구분", "호기"] + [f"{hour}시 발전량(kWh)" for hour in range(1, 25)]
            source.write_text(",".join(header) + "\n" + ",".join([day, "영동태양광", "1"] + ["0"] * 24) + "\n", encoding="utf-8")
        else:
            source.write_text(f"일자\n{day}\n", encoding="utf-8")
        files.append(source)
    hashes = [sha256(source.read_bytes()).hexdigest() for source in files]
    calls = []
    def download(self, year, *, start_month, end_month):
        calls.append((year, start_month, end_month))
        return YearDownloadResult(tuple(
            MonthlyCollectionOutcome(year, month, "received", path=files[i])
            if i < len(files) else MonthlyCollectionOutcome(year, month, "no_export")
            for i, month in enumerate(range(start_month, end_month + 1))
        ))
    monkeypatch.setattr(KoenBrowserDownloader, "download_year_result", download)
    monkeypatch.setattr("solar_forecast.collectors.service.load_local_env", lambda: None)
    cfg = CollectionConfig(date(2026, 10, 31), date(2026, 11, 1),
                           sources=("koen",), output_dir=raw, standardized_output_dir=tmp_path / "silver")
    run = CollectionService(cfg).run_with_manifest()
    payload = json.loads(run.manifest_path.read_text(encoding="utf-8"))
    record, = payload["results"]
    assert calls == [(2026, 10, 11)]  # This slice does not change requested dates.
    assert record["status"] == result
    assert record["rows"] == rows
    assert record["files"][:len(files)] == list(map(str, files))
    assert [outcome["status"] for outcome in record.get("normalization", [])] == statuses
    assert sum(item["role"] == "provider_original_bronze" for item in payload["file_artifacts"]) == len(files)
    assert [sha256(source.read_bytes()).hexdigest() for source in files] == hashes
    for outcome in record.get("normalization", []):
        if outcome["status"] == "failed":
            assert outcome["error"] and outcome["destination"] is None


def test_cli_does_not_exit_successfully_for_partial_collection(monkeypatch, capsys):
    from pathlib import Path

    from solar_forecast.cli import main
    from solar_forecast.collectors.contracts import CollectionResult
    from solar_forecast.collectors.service import CollectionRun

    run = CollectionRun([CollectionResult("koen", "partial")], Path.cwd() / "collection_manifest.json")
    monkeypatch.setattr(CollectionService, "run_with_manifest", lambda self: run)
    with pytest.raises(SystemExit) as exc:
        main(["collect", "--sources", "koen", "--start-date", "2026-10-31"])
    assert exc.value.code == 1
    assert "koen: partial" in capsys.readouterr().out


def test_koen_conflict_retains_previous_month_and_records_unattempted_months(tmp_path, monkeypatch):
    from solar_forecast.collectors.naming import build_solar_download_filename

    raw = tmp_path / "raw"
    bronze = raw / "koen" / "한국남동발전"
    october = bronze / "2026" / build_solar_download_filename(
        "한국남동발전(주)", "월간통합_202610", date(2026, 12, 11))
    november = bronze / "2026" / build_solar_download_filename(
        "한국남동발전(주)", "월간통합_202611", date(2026, 12, 11))
    november.parent.mkdir(parents=True)

    def valid_csv(day, value):
        header = ["일자", "발전구분", "호기"] + [f"{hour}시 발전량(kWh)" for hour in range(1, 25)]
        return (",".join(header) + "\n" + ",".join([day, "영동태양광", "1"] + [value] * 24) + "\n").encode()

    october_bytes = valid_csv("2026-10-01", "1")
    prior_bytes = valid_csv("2026-11-01", "2")
    new_bytes = valid_csv("2026-11-01", "3")
    november.write_bytes(prior_bytes)
    attempts, driver_events = [], []

    class Driver:
        def quit(self):
            driver_events.append("quit")

    def archive(self, driver, year_dir, year, month, max_retry):
        attempts.append((year, month))
        incoming = bronze / "incoming.csv"
        incoming.write_bytes(october_bytes if month == 10 else new_bytes)
        return self._move_original(incoming, october if month == 10 else november)

    monkeypatch.setattr(KoenBrowserDownloader, "_build_driver", lambda self: Driver())
    monkeypatch.setattr(KoenBrowserDownloader, "_open", lambda self, driver: driver_events.append("open"))
    monkeypatch.setattr(KoenBrowserDownloader, "_download_month", archive)
    monkeypatch.setattr("solar_forecast.collectors.service.load_local_env", lambda: None)
    cfg = CollectionConfig(date(2026, 10, 1), date(2027, 1, 1), download_date=date(2026, 12, 11),
                           sources=("koen",), output_dir=raw, standardized_output_dir=tmp_path / "silver")
    run = CollectionService(cfg).run_with_manifest()
    payload = json.loads(run.manifest_path.read_text(encoding="utf-8"))
    record, = payload["results"]
    assert attempts == [(2026, 10), (2026, 11)]
    assert driver_events == ["open", "quit"]
    assert record["status"] == "partial" and record["rows"] == 24
    assert [(r["month"], r["status"]) for r in record["monthly_collection"]] == [
        ("2026-10", "received"), ("2026-11", "conflict"),
        ("2026-12", "not_attempted"), ("2027-01", "not_attempted"),
    ]
    conflict = record["monthly_collection"][1]
    incoming_hash = sha256(new_bytes).hexdigest()
    pending = november.with_suffix(f".{incoming_hash}.csv.pending")
    assert conflict["path"] == str(november)
    assert conflict["archived_sha256"] == sha256(prior_bytes).hexdigest()
    assert conflict["preserved_path"] == str(pending)
    assert conflict["preserved_sha256"] == incoming_hash
    assert october.read_bytes() == october_bytes
    assert november.read_bytes() == prior_bytes
    assert pending.read_bytes() == new_bytes
    assert record["files"][0] == str(october)
    assert len(record["files"]) == 2 and "202610" in record["files"][1]
    assert len(payload["file_artifacts"]) == 2
    assert not any("202611" in row["path"] for row in payload["file_artifacts"])
