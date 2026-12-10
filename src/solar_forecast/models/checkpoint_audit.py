"""Read checkpoint sidecars, not model payloads or optimizer state."""
from __future__ import annotations

import json
from pathlib import Path

from solar_forecast.infrastructure.artifact_store import sha256_file
from solar_forecast.settings import ModelJobConfig, PROJECT_ROOT

from .checkpoint_identity import CHECKPOINT_CONTRACT, CheckpointSettings, training_fingerprint


def _project_path(root: Path, value: Path) -> Path:
    path = value if value.is_absolute() else root / value
    resolved = path.resolve()
    if not resolved.is_relative_to(root):
        raise ValueError(f"Checkpoint inspection requires project-contained paths: {value}")
    return resolved


def inspect_checkpoint_metadata(
    config: ModelJobConfig, *, project_root: Path = PROJECT_ROOT,
) -> dict:
    """Compare the existing training identity; never assert resume is possible."""
    if config.model not in {"xgboost", "cnn_bilstm"}:
        raise ValueError("Checkpoint inspection supports only XGBoost and CNN-BiLSTM")
    root = Path(project_root).resolve()
    config_path = _project_path(root, config.source)
    source_path = Path(config.values["input_dataset"])
    source = _project_path(root, source_path)
    if not (source.is_file() or source.is_dir()):
        raise FileNotFoundError(f"Training input is missing: {source}")
    if source.is_dir():
        # The existing fingerprint also reads the sibling manifest for directory input.
        logical_source = source_path if source_path.is_absolute() else root / source_path
        _project_path(root, logical_source.parent / "model_ready_manifest.json")
        for file in logical_source.rglob("*"):
            _project_path(root, file)

    settings = CheckpointSettings.from_config(config)
    checkpoint_root = _project_path(root, settings.root)
    fingerprint = training_fingerprint(config, project_root=root)
    directory = _project_path(root, checkpoint_root / config.model / fingerprint)
    records = []
    for logical_path in sorted(directory.glob("*.meta.json")):
        path = _project_path(root, logical_path)
        logical_payload = logical_path.with_name(logical_path.name.removesuffix(".meta.json"))
        payload = _project_path(root, logical_payload)
        problems = []
        raw = path.read_bytes()
        try:
            meta = json.loads(raw.decode("utf-8-sig"))
            if not isinstance(meta, dict):
                raise ValueError("Expected JSON object")
        except (UnicodeError, ValueError):
            meta = {}
            problems.append("invalid_metadata")
        for key, expected in (("checkpoint_contract", CHECKPOINT_CONTRACT),
                              ("model", config.model), ("fingerprint", fingerprint)):
            if meta.get(key) != expected:
                problems.append(key)
        if not payload.is_file():
            problems.append("payload_missing")
        expected_suffix = ".pt" if config.model == "cnn_bilstm" else ".json"
        if logical_payload.suffix != expected_suffix:
            problems.append("unexpected_payload_extension")
        if not all(isinstance(meta.get(key), str) and meta[key].strip()
                   for key in ("stage", "signature")):
            problems.append("stage_signature_missing")
        records.append({
            "metadata_path": str(path),
            "checkpoint_path": str(payload),
            "checkpoint_bytes": payload.stat().st_size if payload.is_file() else None,
            "stage": meta.get("stage"),
            "completed": meta.get("completed"),
            "metadata_issues": problems,
        })
    matches = sum(not record["metadata_issues"] for record in records)
    return {
        "model": config.model,
        "config": str(config_path),
        "config_sha256": sha256_file(config_path),
        "dataset": str(source),
        "training_fingerprint": fingerprint,
        "checkpoint_directory": str(directory),
        "checkpoint_enabled": settings.enabled,
        "resume_enabled": settings.resume,
        "checkpoint_status": (
            "MATCHING_METADATA_REQUIRES_STAGE_SIGNATURE" if matches else "NO_MATCHING_METADATA"
        ),
        "checkpoints": records,
        "matching_metadata_count": matches,
        "checkpoint_payload_loaded": False,
        "resume_executed": False,
    }


def audit_checkpoint_config(path: Path, *, project_root: Path = PROJECT_ROOT) -> dict:
    from solar_forecast.settings import load_model_config

    root = Path(project_root).resolve()
    config = load_model_config(_project_path(root, path))
    return inspect_checkpoint_metadata(config, project_root=root)
