"""Public training entry point with the default storage and trainer wiring."""

from __future__ import annotations

import importlib
from pathlib import Path

from solar_forecast.infrastructure.artifact_store import write_manifest
from solar_forecast.settings import ModelJobConfig, PROJECT_ROOT

from .training_service import TrainingManifestWriter, run_model_training


TRAINERS = {
    "xgboost": ("solar_forecast.models.xgboost", "train"),
    "cnn_bilstm": ("solar_forecast.models.cnn_bilstm", "train"),
}


class TrainingService:
    """Keep the public entry point while allowing a supplied manifest writer."""

    def __init__(
        self,
        trainers: dict[str, tuple[str, str]] | None = None,
        *,
        manifest_writer: TrainingManifestWriter | None = None,
    ):
        self.trainers = trainers or TRAINERS
        self._manifest_writer = manifest_writer

    def run(self, config: ModelJobConfig, *, smoke: bool = False) -> Path:
        return run_model_training(
            config,
            smoke=smoke,
            project_root=PROJECT_ROOT,
            trainers=self.trainers,
            write_manifest_record=write_manifest if self._manifest_writer is None else self._manifest_writer,
            load_module=importlib.import_module,
        )


def run_training(config: ModelJobConfig, *, smoke: bool = False) -> Path:
    """Compatibility facade around TrainingService."""
    return TrainingService().run(config, smoke=smoke)
