"""Compatibility entry point that wires the default model-ready manifest writer."""

from __future__ import annotations

from pathlib import Path

from solar_forecast.collectors.metadata import PlantMetadataCatalog
from solar_forecast.datasets.generation_contract import GENERATION_COLUMNS, classify_energy_source
from solar_forecast.infrastructure.artifact_store import write_json_atomic
from solar_forecast.quality.policy import GenerationQualityPolicy

from .dataset_builder import ManifestWriter, ModelDatasetBuilder, ModelDatasetResult
from .engineering import LeakageSafeFeatureEngineer


class NationwideModelDatasetBuilder(ModelDatasetBuilder):
    """Keep legacy callers on the existing atomic JSON writer by default."""

    def __init__(
        self,
        weather_root: Path,
        metadata: PlantMetadataCatalog,
        engineer: LeakageSafeFeatureEngineer | None = None,
        quality_policy: GenerationQualityPolicy | None = None,
        *,
        manifest_writer: ManifestWriter | None = None,
    ):
        super().__init__(
            weather_root,
            metadata,
            engineer,
            quality_policy,
            manifest_writer=write_json_atomic if manifest_writer is None else manifest_writer,
        )


LegacyModelDatasetBuilder = NationwideModelDatasetBuilder

__all__ = [
    "GENERATION_COLUMNS",
    "LegacyModelDatasetBuilder",
    "ModelDatasetResult",
    "NationwideModelDatasetBuilder",
    "classify_energy_source",
]
