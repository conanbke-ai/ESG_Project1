"""Checkpoint identity and settings without model runtime dependencies."""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import sha256
import json
from pathlib import Path
from typing import Any, Mapping

from solar_forecast.infrastructure.artifact_store import sha256_file
from solar_forecast.settings import ModelJobConfig, PROJECT_ROOT


CHECKPOINT_CONTRACT = "solar-training-checkpoint.v2"


def stable_signature(payload: Mapping[str, Any] | list[Any] | tuple[Any, ...]) -> str:
    encoded = json.dumps(
        payload,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
        default=str,
    ).encode("utf-8")
    return sha256(encoded).hexdigest()


def dataset_signature(source: Path) -> str:
    """Fingerprint one file or partitioned dataset independently of the model."""

    source = Path(source)
    if source.is_file():
        return sha256_file(source)
    manifest = source.parent / "model_ready_manifest.json"
    inventory = [
        {
            "path": path.relative_to(source).as_posix(),
            "bytes": path.stat().st_size,
            "mtime_ns": path.stat().st_mtime_ns,
        }
        for path in sorted(source.rglob("*"))
        if path.is_file()
    ]
    return stable_signature(
        {
            "manifest_sha256": sha256_file(manifest) if manifest.exists() else None,
            "partition_inventory": inventory,
        }
    )


def training_fingerprint(config: ModelJobConfig, *, project_root: Path = PROJECT_ROOT) -> str:
    values = json.loads(json.dumps(config.values, ensure_ascii=False, default=str))
    values.pop("resume", None)
    values.pop("checkpoint", None)
    optimizer = values.get("optimizer")
    if isinstance(optimizer, dict):
        for operational_key in (
            "max_trials",
            "timeout_seconds",
            "heartbeat_interval_seconds",
            "grace_period_seconds",
            "max_failed_trial_retries",
        ):
            optimizer.pop(operational_key, None)
    source = Path(str(config.values.get("input_dataset", "")))
    source = source if source.is_absolute() else Path(project_root) / source
    return stable_signature(
        {
            "checkpoint_contract": CHECKPOINT_CONTRACT,
            "model": config.model,
            "profile": config.profile,
            "model_values": values,
            "dataset": dataset_signature(source),
        }
    )


@dataclass(frozen=True)
class CheckpointSettings:
    enabled: bool = True
    resume: bool = True
    root: Path = Path("artifacts/checkpoints")
    cnn_every_epochs: int = 1
    xgboost_every_rounds: int = 50

    @classmethod
    def from_config(cls, config: ModelJobConfig) -> "CheckpointSettings":
        raw = config.values.get("checkpoint", {})
        if not isinstance(raw, Mapping):
            raise ValueError("checkpoint configuration must be an object")
        settings = cls(
            enabled=bool(raw.get("enabled", True)),
            resume=bool(raw.get("resume", config.values.get("resume", True))),
            root=Path(str(raw.get("root", "artifacts/checkpoints"))),
            cnn_every_epochs=int(raw.get("cnn_every_epochs", 1)),
            xgboost_every_rounds=int(raw.get("xgboost_every_rounds", 50)),
        )
        if min(settings.cnn_every_epochs, settings.xgboost_every_rounds) < 1:
            raise ValueError("checkpoint save intervals must be positive")
        return settings
