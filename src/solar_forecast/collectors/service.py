from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from datetime import datetime
import logging
from pathlib import Path

from solar_forecast.artifacts.manifest import write_json_atomic
from solar_forecast.jobs.contracts import (
    COLLECTION_MANIFEST_CONTRACT,
    JOB_CONTRACT_SCHEMA_VERSION,
)
from solar_forecast.infrastructure.error_report import write_error_report
from solar_forecast.infrastructure.local_env import load_local_env

from .base import CollectionResult
from .collector_factory import CollectorFactory, build_collector_factories
from .config import CollectionConfig
from .csv_artifacts import inspect_csv_artifact


logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class CollectionRun:
    results: list[CollectionResult]
    manifest_path: Path


class CollectionService:
    """Application service that isolates collectors and owns run artifacts."""

    def __init__(
        self,
        config: CollectionConfig,
        *,
        factories: Mapping[str, CollectorFactory] | None = None,
    ):
        self.config = config
        self._factories = build_collector_factories(config) if factories is None else dict(factories)

    def run(self) -> list[CollectionResult]:
        return self.run_with_manifest().results

    def run_with_manifest(self) -> CollectionRun:
        load_local_env()
        run_dir = self.config.output_dir / "runs" / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        run_dir.mkdir(parents=True, exist_ok=False)
        results = [self._collect(source, run_dir) for source in self.config.sources]
        manifest = {
            "contract": COLLECTION_MANIFEST_CONTRACT,
            "schema_version": JOB_CONTRACT_SCHEMA_VERSION,
            "started_at": datetime.now().isoformat(),
            "start_date": self.config.start_date.isoformat(),
            "end_date": self.config.end_date.isoformat(),
            "results": [
                {
                    "source": r.source, "status": r.status, "rows": r.rows,
                    "files": [str(p) for p in r.files], "message": r.message,
                    **({"normalization": [item.as_dict() for item in r.normalization]} if r.normalization else {}),
                    **({"monthly_collection": [item.as_dict() for item in r.monthly_collection]}
                       if r.monthly_collection else {}),
                }
                for r in results
            ],
            "file_artifacts": [
                {
                    **inspect_csv_artifact(path).as_dict(),
                    "role": (
                        "standardized_silver"
                        if self.config.standardized_output_dir in path.parents
                        else "provider_original_bronze"
                    ),
                }
                for result in results
                for path in result.files
                if path.suffix.lower() == ".csv" and path.exists()
            ],
        }
        manifest_path = run_dir / "collection_manifest.json"
        write_json_atomic(manifest_path, manifest)
        return CollectionRun(results, manifest_path.resolve())

    def _collect(self, source: str, run_dir: Path) -> CollectionResult:
        factory = self._factories.get(source)
        if factory is None:
            return CollectionResult(source, "unsupported", message="Unknown source")
        try:
            logger.info("Collecting %s", source)
            return factory().collect()
        except Exception as exc:
            write_error_report(run_dir / source, exc, stage=f"collection:{source}")
            return CollectionResult(source, "failed", message=str(exc))


def collect_all(config: CollectionConfig) -> list[CollectionResult]:
    """Compatibility facade; new code should instantiate CollectionService."""
    return CollectionService(config).run()
