"""HTML 보고서와 수집 결과 계약의 기존 동작을 확인한다."""
from pathlib import Path

import pandas as pd

from solar_forecast.collectors import base, contracts, generation, kma, openapi, service
from solar_forecast.pipeline import html_report_adapter, reporting


def test_collectors_keep_the_same_result_type():
    assert base.Collector is contracts.Collector
    for module in (base, generation, kma, openapi, service):
        assert module.CollectionResult is contracts.CollectionResult
    first = base.CollectionResult("kospo", "cached")
    second = contracts.CollectionResult("kospo", "cached")
    first.files.append(Path("기존.csv"))
    assert first.rows == second.rows == 0
    assert first.message == second.message == ""
    assert second.files == []


def test_legacy_html_report_preserves_preview_and_output_path(tmp_path):
    assert reporting.HtmlReportWriter is html_report_adapter.HtmlReportWriter
    assert reporting.build_html_report is html_report_adapter.build_html_report
    target = tmp_path / "발전량" / "보고서.html"
    source = Path("원본<&>.csv")
    preview = pd.DataFrame({"발전소": [f"시험행 {i:03}" for i in range(101)]})
    assert reporting.HtmlReportWriter().write({"MAE<&>": 1.25}, preview, source, target) == target
    html = target.read_text(encoding="utf-8")
    assert '<html lang="ko">' in html
    assert "원본&lt;&amp;&gt;.csv" in html
    assert "MAE&lt;&amp;&gt;" in html
    assert "1.250000" in html
    assert "시험행 099" in html and "시험행 100" not in html
