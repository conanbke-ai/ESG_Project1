"""Official-source data collectors."""

from typing import TYPE_CHECKING

from .config import CollectionConfig
from .service import CollectionService, collect_all
from .admission import (
    CollectedGenerationAdmissionResult,
    CollectedGenerationAdmissionService,
)
from .normalization import (
    DailyWideGenerationNormalizer,
    EwpTrainingNormalizer,
    KrcYeongamGenerationNormalizer,
    KoenGenerationNormalizer,
)
from .candidates import KrcYeongamCandidateIntakeService
from .openapi import KomipoRenewableCollector

__all__ = [
    "CollectedGenerationAdmissionResult",
    "CollectedGenerationAdmissionService",
    "CollectionConfig",
    "CollectionService",
    "DailyWideGenerationNormalizer",
    "EwpTrainingNormalizer",
    "HistoricalGenerationStandardizationService",
    "KrcYeongamCandidateIntakeService",
    "KrcYeongamGenerationNormalizer",
    "KoenGenerationNormalizer",
    "KomipoRenewableCollector",
    "collect_all",
]


if TYPE_CHECKING:
    from solar_forecast.datasets.archive_standardizer import HistoricalGenerationStandardizationService


def __getattr__(name: str):
    if name == "HistoricalGenerationStandardizationService":
        from solar_forecast.datasets.archive_standardizer import (
            HistoricalGenerationStandardizationService,
        )

        globals()[name] = HistoricalGenerationStandardizationService
        return HistoricalGenerationStandardizationService
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
