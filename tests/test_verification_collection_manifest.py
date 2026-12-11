from datetime import date
import json
from pathlib import Path

import pytest

from solar_forecast.artifacts.manifest import write_json_atomic
from solar_forecast.collectors import CollectionConfig, CollectionService
from solar_forecast.collectors.base import CollectionResult
from solar_forecast.verification import PipelineVerificationService, VerificationConfig


def _collection(root):
    return CollectionConfig(
        start_date=date(2025, 1, 1),
        end_date=date(2025, 1, 2),
        sources=("synthetic",),
        output_dir=root / "custom",
        standardized_output_dir=root / "silver",
    )


def _verify(root, **kwargs):
    return PipelineVerificationService(VerificationConfig(
        project_root=root, prepare_data=False, train_models=(), build_dashboard=False, **kwargs,
    )).run()


def _evidence(path, source, status):
    write_json_atomic(path, {"results": [{"source": source, "status": status}]})


@pytest.fixture
def fake_collector(tmp_path, monkeypatch):
    import sys
    module = sys.modules[CollectionService.__module__]
    monkeypatch.setattr(module, "load_local_env", lambda: None)
    state = {"status": "downloaded", "written": None}

    def collect(self, source, run_dir):
        state["written"] = run_dir / "collection_manifest.json"
        _evidence(run_dir.parent / "99999999" / "collection_manifest.json", "unrelated-C", "failed")
        _evidence(tmp_path / "file/raw/runs/99999999/collection_manifest.json", "unrelated-default", "failed")
        return CollectionResult(source, state["status"], rows=1)

    monkeypatch.setattr(CollectionService, "_collect", collect)
    return state


@pytest.mark.parametrize("history", ["absent", "failed-default", "failed-explicit", "invalid-explicit"])
def test_exact_current_manifest_ignores_unrelated_and_old_records(tmp_path, fake_collector, history):
    explicit = None
    if history == "failed-default":
        _evidence(tmp_path / "file/raw/runs/old/collection_manifest.json", "old-A", "failed")
    elif history != "absent":
        explicit = Path("history.json")
        if history == "failed-explicit":
            _evidence(tmp_path / explicit, "old-A", "failed")
        else:
            (tmp_path / explicit).write_text("{not JSON", encoding="utf-8")
    result = _verify(tmp_path, collect=True, collection_config=_collection(tmp_path), collection_manifest=explicit)
    report = json.loads(result.report_path.read_text())
    assert result.status == "passed"
    assert report["summary"]["warnings"] == 0
    assert report["summary"]["historical_warnings"] == 1
    historical, run, after = (step["details"] for step in result.steps)
    assert historical["scope"] == "historical"
    assert after["scope"] == "current"
    assert Path(run["manifest_path"]) == Path(after["manifest_path"]) == fake_collector["written"]
    assert [row["source"] for row in after["sources"]] == ["synthetic"]


def test_without_collection_explicit_manifest_retains_status_and_scope(tmp_path, fake_collector):
    _evidence(tmp_path / "history.json", "old-A", "failed")
    result = _verify(tmp_path, collection_manifest=Path("history.json"))
    assert result.status == "passed_with_warnings"
    assert fake_collector["written"] is None
    details = result.steps[0]["details"]
    assert details["manifest_path"] == str(tmp_path / "history.json")
    assert details["sources"][0]["source"] == "old-A"


@pytest.mark.parametrize("allowed", [True, False])
@pytest.mark.parametrize("status", ["failed", "partial"])
def test_actual_current_failure_is_not_hidden_by_historical_success(tmp_path, fake_collector, allowed, status):
    _evidence(tmp_path / "history.json", "old-A", "downloaded")
    fake_collector["status"] = status
    opts = dict(collect=True, collection_config=_collection(tmp_path), collection_manifest=Path("history.json"),
                allow_collection_failures=allowed)
    if allowed:
        result = _verify(tmp_path, **opts)
        assert result.status == "passed_with_warnings"
        assert result.steps[-1]["details"]["sources"][0]["status"] == status
    else:
        with pytest.raises(RuntimeError, match=f"Official collection failed: synthetic:{status}"):
            _verify(tmp_path, **opts)


def test_missing_current_evidence_fails_without_falling_back(tmp_path, fake_collector, monkeypatch):
    original = CollectionService.run_with_manifest
    def remove_manifest(self):
        run = original(self)
        run.manifest_path.unlink()
        return run
    monkeypatch.setattr(CollectionService, "run_with_manifest", remove_manifest)
    with pytest.raises(RuntimeError, match="Current collection manifest was not written"):
        _verify(tmp_path, collect=True, collection_config=_collection(tmp_path))


def test_old_collection_api_still_returns_rows(tmp_path, fake_collector):
    rows = CollectionService(_collection(tmp_path)).run()
    assert isinstance(rows, list)
    assert [(row.source, row.status) for row in rows] == [("synthetic", "downloaded")]
    assert fake_collector["written"].is_file()


def test_verify_cli_uses_exact_manifest_from_custom_output(tmp_path, fake_collector, monkeypatch, capsys):
    from solar_forecast.cli import main
    from solar_forecast import verification_commands

    monkeypatch.setattr(verification_commands, "PROJECT_ROOT", tmp_path)
    main([
        "verify-e2e", "--collect", "--start-date", "2025-01-01",
        "--end-date", "2025-01-02", "--sources", "synthetic",
        "--collection-output-dir", str(tmp_path / "custom"),
        "--collection-standardized-output-dir", str(tmp_path / "silver"),
        "--report-root", str(tmp_path / "reports"),
        "--skip-prepare", "--models", "", "--skip-dashboard",
    ])
    assert "E2E verification: passed\n" in capsys.readouterr().out
    report_path, = (tmp_path / "reports").glob("*/verification_report.json")
    report = json.loads(report_path.read_text())
    assert Path(report["steps"][-1]["details"]["manifest_path"]) == fake_collector["written"]
