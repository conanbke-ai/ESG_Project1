from datetime import date
from hashlib import sha256
import json
import sys
from types import ModuleType, SimpleNamespace
from unittest.mock import Mock

import pytest

from solar_forecast.collectors import CollectionConfig, CollectionService
from solar_forecast.collectors import koen_browser
from solar_forecast.collectors.koen_dates import inspect_requested_month


def fixture(dates, encoding="utf-8"):
    header = ["일자", "발전구분", "호기"] + [f"{hour}시 발전량(kWh)" for hour in range(1, 25)]
    records = [",".join(header)]
    records += [",".join([day, "영동태양광", "1"] + ["0"] * 24) + "," for day in dates]
    return ("\n".join(records) + "\n").encode(encoding)


@pytest.mark.parametrize("dates,issue,start,end", [
    (["2026-10-28"], "outside_requested_month", "2026-10-28", "2026-10-28"),
    (["2026-11-01", "2026-10-31"], "mixed_requested_month", "2026-10-31", "2026-11-01"),
    (["2026-11-11", "2026-11-01"], None, "2026-11-01", "2026-11-11"),
    ([], "no_date_evidence", None, None),
    (["2026-11-01", "2026-11-31"], "invalid_date_or_csv", "2026-11-01", "2026-11-01"),
    (["2025-11-01"], "outside_requested_month", "2025-11-01", "2025-11-01"),
])
@pytest.mark.parametrize("encoding", ["utf-8-sig", "cp949"])
def test_raw_dates_check_the_entire_month_before_transform(tmp_path, dates, issue, start, end, encoding):
    path = tmp_path / "provider.csv"
    path.write_bytes(fixture(dates, encoding))
    result = inspect_requested_month(path, 2026, 11)
    assert (result.issue, result.observed_start, result.observed_end) == (issue, start, end)


@pytest.mark.parametrize("overwrite", [False, True])
def test_late_october_does_not_become_november_in_collector_manifest(tmp_path, monkeypatch, overwrite):
    driver = Mock()
    selenium = ModuleType("selenium.webdriver.common.by")
    selenium.By = SimpleNamespace(XPATH="xpath")
    monkeypatch.setitem(sys.modules, selenium.__name__, selenium)
    monkeypatch.setattr(koen_browser.KoenBrowserDownloader, "_build_driver", lambda self: driver)
    monkeypatch.setattr(koen_browser.KoenBrowserDownloader, "_open", lambda self, driver: None)
    monkeypatch.setattr(koen_browser.time, "sleep", lambda _: None)
    monkeypatch.setattr("solar_forecast.collectors.service.load_local_env", lambda: None)
    calls = []
    original = fixture(["2026-10-30"], "cp949")

    def wait(self, before):
        calls.append(1)
        if len(calls) <= 3:
            return None  # October exhausts three attempts.
        arrived = self.output_root / "provider.csv"
        assert arrived not in before
        arrived.write_bytes(original)  # October arrives after the November click.
        return arrived

    monkeypatch.setattr(koen_browser.KoenBrowserDownloader, "_wait_for_csv", wait)
    raw = tmp_path / "raw"
    silver = tmp_path / "silver"
    cfg = CollectionConfig(date(2026, 10, 1), date(2026, 12, 1), download_date=date(2026, 12, 11),
                           sources=("koen",), output_dir=raw, standardized_output_dir=silver, overwrite=overwrite)
    run = CollectionService(cfg).run_with_manifest()
    payload = json.loads(run.manifest_path.read_text(encoding="utf-8"))
    record, = payload["results"]
    oct_, nov, dec = record["monthly_collection"]
    assert [(x["month"], x["status"]) for x in (oct_, nov, dec)] == [
        ("2026-10", "no_export"), ("2026-11", "scope_unverified"), ("2026-12", "not_attempted"),
    ]
    assert len(calls) == 4
    driver.quit.assert_called_once()
    assert record["status"] == "failed" and record["rows"] == 0
    assert not payload["file_artifacts"] and not record["files"]
    assert list(raw.rglob("*.csv")) == list(silver.rglob("*.csv")) == []
    held, = raw.rglob("*.csv.pending")
    assert str(held) == nov["preserved_path"]
    assert held.read_bytes() == original
    assert nov["preserved_sha256"] == sha256(original).hexdigest()
    assert nov["scope_issue"] == "outside_requested_month"
    assert nov["observed_start"] == nov["observed_end"] == "2026-10-30"
