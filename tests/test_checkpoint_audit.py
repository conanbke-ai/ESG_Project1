from pathlib import Path
import json

import pytest

from solar_forecast.models.checkpoint_audit import audit_checkpoint_config
from solar_forecast.models.checkpoint_identity import CHECKPOINT_CONTRACT


@pytest.fixture
def config(tmp_path):
    (tmp_path / "gold.csv").write_bytes(b"plant_id,generation_mwh\nsite,1\n")
    path = tmp_path / "model.json"
    path.write_text(json.dumps({
        "model": "xgboost", "input_dataset": "gold.csv",
        "checkpoint": {"root": "checkpoints"},
    }), encoding="utf-8")
    return path


def inspect(config):
    return audit_checkpoint_config(config, project_root=config.parent)


def test_no_checkpoint_does_not_create_any_file(config):
    files = set(config.parent.rglob("*"))
    report = inspect(config)
    assert report["checkpoint_status"] == "NO_MATCHING_METADATA"
    assert report["matching_metadata_count"] == 0
    assert not Path(report["checkpoint_directory"]).exists()
    assert set(config.parent.rglob("*")) == files


def test_matching_sidecar_is_not_resume_success(config, monkeypatch):
    empty = inspect(config)
    directory = Path(empty["checkpoint_directory"])
    directory.mkdir(parents=True)
    payload = directory / "optimization.json"
    payload.write_bytes(b"deliberately not a model")
    metadata_file = payload.with_suffix(".json.meta.json")
    metadata_file.write_text(json.dumps({
        "checkpoint_contract": CHECKPOINT_CONTRACT,
        "model": "xgboost", "fingerprint": empty["training_fingerprint"],
        "stage": "optimization", "signature": "unverified-stage",
    }), encoding="utf-8")
    original_open = Path.open

    def guarded_open(path, *args, **kwargs):
        assert path != payload, "Checkpoint payload must never be opened"
        return original_open(path, *args, **kwargs)

    monkeypatch.setattr(Path, "open", guarded_open)
    report = inspect(config)
    assert report["checkpoint_status"] == "MATCHING_METADATA_REQUIRES_STAGE_SIGNATURE"
    assert report["matching_metadata_count"] == 1
    assert not report["checkpoint_payload_loaded"] and not report["resume_executed"]
    for mutation, reason in [("null", "invalid_metadata"), ("{", "invalid_metadata")]:
        metadata_file.write_text(mutation, encoding="utf-8")
        assert reason in inspect(config)["checkpoints"][0]["metadata_issues"]


def test_data_value_change_changes_current_fingerprint(config):
    first = inspect(config)
    (config.parent / "gold.csv").write_bytes(b"plant_id,generation_mwh\nsite,2\n")
    assert inspect(config)["training_fingerprint"] != first["training_fingerprint"]


def test_metadata_without_payload_is_not_a_match(config):
    empty = inspect(config)
    directory = Path(empty["checkpoint_directory"])
    directory.mkdir(parents=True)
    (directory / "opt.json.meta.json").write_text(json.dumps({
        "checkpoint_contract": CHECKPOINT_CONTRACT, "model": "xgboost",
        "fingerprint": empty["training_fingerprint"], "stage": "opt", "signature": "fixture",
    }), encoding="utf-8")
    report = inspect(config)
    assert report["checkpoint_status"] == "NO_MATCHING_METADATA"
    assert report["checkpoints"][0]["metadata_issues"] == ["payload_missing"]


def test_disabled_settings_are_reported_without_creating_checkpoint(config):
    values = json.loads(config.read_text())
    values["checkpoint"].update(enabled=False, resume=False)
    config.write_text(json.dumps(values))
    report = inspect(config)
    assert not report["checkpoint_enabled"] and not report["resume_enabled"]


def test_external_path_is_not_audited(config):
    values = json.loads(config.read_text())
    values["input_dataset"] = "../outside.csv"
    config.write_text(json.dumps(values))
    with pytest.raises(ValueError, match="project-contained"):
        inspect(config)


def test_cli(config, monkeypatch, capsys):
    from solar_forecast import settings
    from solar_forecast.cli import main

    monkeypatch.setattr(settings, "PROJECT_ROOT", config.parent)
    main(["audit-checkpoint", "--config", config.name])
    assert json.loads(capsys.readouterr().out)["checkpoint_status"] == "NO_MATCHING_METADATA"
    with pytest.raises(SystemExit) as exc:
        main(["audit-checkpoint", "--config", "missing.json"])
    assert exc.value.code == 2
    assert json.loads(capsys.readouterr().out)["checkpoint_status"] == "ERROR"
