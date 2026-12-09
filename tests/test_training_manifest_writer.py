from __future__ import annotations

import json
from types import SimpleNamespace

import pytest

from solar_forecast.jobs import training
from solar_forecast.jobs.lock import TrainingAlreadyRunning, exclusive_training_lock
from solar_forecast.settings import ModelJobConfig


@pytest.fixture
def config(tmp_path, monkeypatch):
    monkeypatch.setattr(training, "PROJECT_ROOT", tmp_path)
    return ModelJobConfig(
        model="xgboost",
        profile="test",
        values={
            "output_root": "artifacts/models/xgboost",
            "energy_source_filter": "solar",
            "target_column": "generation_mwh",
            "forecast_horizon_hours": 24,
            "evaluation_protocol": "rolling_origin",
        },
        source=tmp_path / "config.json",
    )


def test_public_training_failure_still_writes_failure_manifest_and_releases_lock(config, tmp_path, monkeypatch):
    failure = ValueError("fixture training refused")
    lock = tmp_path / "artifacts" / ".training.lock"

    def fake_train(config, run_dir, smoke):
        assert lock.exists()
        assert json.loads((run_dir / "manifest.json").read_text())["status"] == "running"
        raise failure

    monkeypatch.setattr(training.importlib, "import_module", lambda name: SimpleNamespace(train=fake_train))
    with pytest.raises(ValueError) as raised:
        training.run_training(config)
    assert raised.value is failure
    [path] = list(tmp_path.glob("artifacts/models/xgboost/*/manifest.json"))
    doc = json.loads(path.read_text())
    assert doc["status"] == "failed"
    assert doc["details"]["error"] == "fixture training refused"
    assert doc["details"]["run_context"]["execution_mode"] == "full"
    assert not lock.exists()


@pytest.mark.parametrize("scenario", ["success", "trainer_failure", "lock_contention"])
def test_training_statuses_are_sent_to_writer_without_default_write(config, tmp_path, monkeypatch, scenario):
    lock = tmp_path / "artifacts" / ".training.lock"
    emitted = []
    calls = []
    failure = RuntimeError("fixture failed without a real model")

    def record(path, *, status, model, run_id, details):
        emitted.append((path, status, model, run_id, details, lock.exists()))
        return path

    def fake_train(config, run_dir, smoke):
        assert lock.exists()
        assert emitted[-1][1] == "running"
        assert smoke
        calls.append(run_dir)
        if scenario == "trainer_failure":
            raise failure
        return {"metrics": {"fixture": 1}}

    monkeypatch.setattr(training.importlib, "import_module", lambda name: SimpleNamespace(train=fake_train))
    svc = training.TrainingService(manifest_writer=record)
    if scenario == "success":
        assert svc.run(config, smoke=True) == calls[0]
    elif scenario == "trainer_failure":
        with pytest.raises(RuntimeError) as raised:
            svc.run(config, smoke=True)
        assert raised.value is failure
    else:
        with exclusive_training_lock(lock, "cnn_bilstm"):
            with pytest.raises(TrainingAlreadyRunning):
                svc.run(config, smoke=True)
            assert lock.exists()

    start, end = emitted
    assert start[0] == end[0]
    assert start[0].name == "manifest.json"
    assert start[1] == "running"
    assert end[1] == ("completed" if scenario == "success" else "failed")
    assert start[2:4] == end[2:4]
    assert start[3] == start[0].parent.name
    assert start[4]["run_context"] == end[4]["run_context"]
    assert end[4]["run_context"]["execution_mode"] == "smoke"
    assert start[5] == end[5] == (scenario == "lock_contention")
    assert len(calls) == (0 if scenario == "lock_contention" else 1)
    assert not start[0].exists()
    assert not lock.exists()
