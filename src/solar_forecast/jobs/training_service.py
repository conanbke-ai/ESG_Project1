"""Orchestrate a training run without choosing its manifest storage."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from types import ModuleType
from typing import Any, Callable, Mapping, Protocol

from solar_forecast.settings import ModelJobConfig

from .lock import exclusive_training_lock


class TrainingManifestWriter(Protocol):
    def __call__(
        self, path: Path, *, status: str, model: str, run_id: str, details: dict[str, Any]
    ) -> Path: ...


def run_model_training(
    config: ModelJobConfig,
    *,
    smoke: bool,
    project_root: Path,
    trainers: Mapping[str, tuple[str, str]],
    write_manifest_record: TrainingManifestWriter,
    load_module: Callable[[str], ModuleType],
) -> Path:
    """Run the selected trainer and record its status under the existing lock contract."""
    if config.model not in trainers:
        raise ValueError("Hybrid does not train base models; use the hybrid command")
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    run_dir = project_root / config.values["output_root"] / run_id
    manifest_path = run_dir / "manifest.json"
    lock_path = project_root / "artifacts" / ".training.lock"
    run_context = {
        "execution_mode": "smoke" if smoke else "full",
        "energy_source": config.values.get("energy_source_filter"),
        "target": config.values.get("target_column"),
        "target_unit": "MWh",
        "horizon_hours": config.values.get("forecast_horizon_hours"),
        "evaluation_protocol": config.values.get("evaluation_protocol"),
    }
    write_manifest_record(
        manifest_path,
        status="running",
        model=config.model,
        run_id=run_id,
        details={"run_context": run_context},
    )
    try:
        with exclusive_training_lock(lock_path, config.model):
            module_name, function_name = trainers[config.model]
            trainer: Callable = getattr(load_module(module_name), function_name)
            result = trainer(config, run_dir=run_dir, smoke=smoke)
        write_manifest_record(
            manifest_path,
            status="completed",
            model=config.model,
            run_id=run_id,
            details={**result, "run_context": run_context},
        )
        return run_dir
    except Exception as exc:
        write_manifest_record(
            manifest_path,
            status="failed",
            model=config.model,
            run_id=run_id,
            details={"error": str(exc), "run_context": run_context},
        )
        raise
