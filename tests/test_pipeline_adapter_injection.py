import json
from pathlib import Path
from types import SimpleNamespace

import pandas as pd
import pytest

from solar_forecast.pipeline import ForecastPipeline, PipelineConfig, PipelineResult
from solar_forecast.pipeline.service import ForecastPipeline as LegacyPipeline
from solar_forecast.pipeline.service import PipelineResult as LegacyResult
from solar_forecast.pipeline.forecast_pipeline import run_steps


def fail_with(error):
    def fail(*args, **kwargs):
        raise error
    return fail


def test_old_import_and_default_ingestion_error(tmp_path):
    assert LegacyPipeline is ForecastPipeline
    assert LegacyResult is PipelineResult
    missing = tmp_path / "absent.csv"
    cfg = PipelineConfig(target_column="target", data_path=missing, output_dir=tmp_path / "runs")
    with pytest.raises(FileNotFoundError):
        ForecastPipeline(cfg).run()
    (log,) = cfg.output_dir.glob("*/error.log")
    data = json.loads(log.read_text().split("\n\nTRACEBACK",1)[0])
    assert data["stage"] == "ingestion"
    assert data["exception_type"] == "FileNotFoundError"
    assert data["context"]["data_path"] == str(missing)


@pytest.mark.parametrize("stage", ["preprocessing", "training_and_evaluation", "html_reporting"])
def test_forwards_failure_to_supplied_writer_without_swallowing_it(tmp_path, stage):
    error = RuntimeError("synthetic failure")
    frame = pd.DataFrame({"target": [2.0], "feature": [1.0]})
    prepared = SimpleNamespace(frame=frame, feature_columns=["feature"], dropped_rows=0)
    source = tmp_path / "synthetic.csv"
    cfg = PipelineConfig("target", data_path=source, output_dir=tmp_path / "runs")
    repository = SimpleNamespace(load=lambda *_: (source, frame))
    preprocessor = SimpleNamespace(transform=fail_with(error) if stage=="preprocessing" else lambda *_: prepared)
    trainer = SimpleNamespace(execute=fail_with(error) if stage=="training_and_evaluation" else lambda *_: ({"checkpoint_path":"synthetic.ckpt"},{"metrics":{}, "anomalies":pd.DataFrame()}))
    reporter = SimpleNamespace(write=fail_with(error))
    seen = []
    def writer(directory, exc, *, stage, context):
        seen.append((directory, exc, stage, context))
        return directory / "unused.log"
    with pytest.raises(RuntimeError) as result:
        ForecastPipeline(cfg, repository, preprocessor, trainer, reporter, error_writer=writer).run()
    assert result.value is error
    assert len(seen) == 1
    assert seen[0][0].parent == cfg.output_dir
    assert seen[0][1:] == (error, stage, {"data_path":source,"input_dir":cfg.input_dir,"target":"target"})
    assert not list(cfg.output_dir.glob("*/error.log"))


def test_success_emits_manifest_without_calling_error_writer(tmp_path):
    frame = pd.DataFrame({"target": [2.0], "feature": [1.0]})
    anomalies = pd.DataFrame({"is_outlier": [False]})
    cfg = PipelineConfig("target", output_dir=tmp_path)
    def write(*args):
        out = args[-1]
        out.write_text("test", encoding="utf-8")
        return out
    result = run_steps(
        cfg, SimpleNamespace(load=lambda *_: (Path("synthetic.csv"), frame)),
        SimpleNamespace(transform=lambda *_: SimpleNamespace(frame=frame,feature_columns=["feature"],dropped_rows=0)),
        SimpleNamespace(execute=lambda *_: ({"checkpoint_path":"synthetic.ckpt"},{"metrics":{"mae":0.2},"anomalies":anomalies})),
        SimpleNamespace(write=write),
        fail_with(AssertionError("error writer called on success")),
    )
    assert result.report_path.is_file()
    data = json.loads((result.run_dir/"manifest.json").read_text())
    assert data["status"] == "completed"
    assert data["metrics"] == {"mae":0.2}
    assert data["anomaly_count"] == 0


def test_existing_cli_writes_default_error_report(tmp_path):
    from solar_forecast.cli import main

    source = tmp_path / "not-found.csv"
    output = tmp_path / "cli-runs"
    with pytest.raises(FileNotFoundError):
        main(["pipeline", "target", "--data", str(source), "--output-dir", str(output)])
    (log,) = output.glob("*/error.log")
    data = json.loads(log.read_text().split("\n\nTRACEBACK", 1)[0])
    assert data["stage"] == "ingestion"
    assert data["context"]["data_path"] == str(source)
