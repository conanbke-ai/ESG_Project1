from __future__ import annotations

import json
from pathlib import Path

import pytest

from solar_forecast.artifacts.manifest import write_json_atomic
from solar_forecast.settings import ModelJobConfig
from solar_forecast.verification import PipelineVerificationService, VerificationConfig


@pytest.mark.parametrize(
    ("prepare", "layout", "explicit", "failure"),
    [
        (True, "partitions", None, None),
        (True, "file", None, None),
        (True, "missing", None, "does not exist"),
        (True, "empty", None, "has no model partitions"),
        (True, "partitions", "matching", None),
        (True, "partitions", "historical", "does not match"),
        (False, "partitions", "historical", None),
        (False, "partitions", None, None),
    ],
)
def test_verification_training_data_lineage(tmp_path, monkeypatch, prepare, layout, explicit, failure):
    old = tmp_path / "file/standardized/model_ready_parts"
    old.mkdir(parents=True)
    (old / "part.csv.gz").write_text("old", encoding="utf-8")
    fresh = tmp_path / "custom-output"
    fresh.mkdir()
    partitions = fresh / "model_ready_parts"
    if layout in {"partitions", "empty"}:
        partitions.mkdir()
    if layout == "partitions":
        (partitions / "part.csv.gz").write_text("new partitions", encoding="utf-8")
    flat = fresh / "model_ready.csv.gz"
    flat.write_text("new file", encoding="utf-8")
    calls = []

    def fake_prepare(service):
        assert service._resolve(service.config.standardized_output_dir) == fresh
        return {
            "model_dataset": str(flat),
            "partitioned_dataset": str(partitions) if layout != "file" else None,
        }

    class FakeTraining:
        def run(self, config, *, smoke):
            supplied = config.values["input_dataset"]
            source = tmp_path / supplied
            marker = source / "part.csv.gz" if source.is_dir() else source
            calls.append((supplied, marker.read_text(encoding="utf-8")))
            run = tmp_path / config.model
            write_json_atomic(run / "manifest.json", {"status": "completed"})
            return run

    model_names = ("xgboost", "cnn_bilstm")
    default_path = Path("file/standardized/model_ready_parts")
    configured = str(partitions if explicit == "matching" else default_path)
    monkeypatch.setattr(PipelineVerificationService, "_run_prepare_data", fake_prepare)
    monkeypatch.setattr("solar_forecast.verification.TrainingService", FakeTraining)
    monkeypatch.setattr(
        "solar_forecast.verification.load_model_config",
        lambda p: ModelJobConfig(p.stem, "synthetic", {"input_dataset": configured}, p),
    )
    service = PipelineVerificationService(VerificationConfig(
        project_root=tmp_path,
        prepare_data=prepare,
        standardized_output_dir=Path("custom-output"),
        train_models=model_names,
        model_config_paths={name: Path(f"custom/{name}.json") for name in model_names}
        if explicit else {},
        build_dashboard=False,
    ))
    if failure:
        with pytest.raises(RuntimeError, match=failure):
            service.run()
        assert not calls
        report_path, = tmp_path.glob("artifacts/verification/e2e/*/verification_report.json")
        report = json.loads(report_path.read_text(encoding="utf-8"))
        assert report["status"] == "failed"
        assert report["steps"][-1]["name"] == "train_xgboost"
        return

    result = service.run()
    if not prepare:
        expected = (str(default_path), "old")
    elif layout == "file":
        expected = (str(flat), "new file")
    else:
        expected = (str(partitions), "new partitions")
    assert calls == [expected, expected]
    assert [step["details"]["input_dataset"] for step in result.steps
            if step["name"].startswith("train_")] == [expected[0], expected[0]]
