"""Construction of the existing source-specific collection adapters."""
from __future__ import annotations

from collections.abc import Callable

from .config import CollectionConfig, load_source_catalog
from .contracts import Collector
from .generation import (
    DataGoFileCollector,
    DataGoDatasetSpec,
    EwpAttachmentSpec,
    EwpTrainingDataCollector,
    KoenHomepageCollector,
)
from .kma import KmaAsosHourlyCollector
from .openapi import KomipoRenewableCollector
from .normalization import (
    DailyWideGenerationNormalizer,
    IWEST_WIDE_SCHEMA,
    KOSPO_WIDE_SCHEMA,
)


CollectorFactory = Callable[[], Collector]


def build_collector_factories(config: CollectionConfig) -> dict[str, CollectorFactory]:
    """Use the current source catalog and instantiate adapters only when selected."""
    catalog = load_source_catalog()
    kospo = catalog["kospo"]
    ewp = catalog["ewp"]
    iwest = catalog["iwest"]
    kospo_spec = DataGoDatasetSpec(
        "kospo",
        kospo["dataset_id"],
        kospo["detail_id"],
        kospo["organization"],
        kospo["detail_name"],
    )
    iwest_spec = DataGoDatasetSpec(
        "iwest",
        iwest["dataset_id"],
        iwest["detail_id"],
        iwest["organization"],
        iwest["detail_name"],
    )
    ewp_spec = EwpAttachmentSpec(
        detail_url=ewp["dataset_page"],
        download_url=ewp["download_url"],
        attachment_id=ewp["attachment_id"],
        order_number=ewp["order_number"],
        page_code=ewp["page_code"],
        organization=ewp["organization"],
        detail_name=ewp["detail_name"],
    )
    return {
        "koen": lambda: KoenHomepageCollector(config),
        "kospo": lambda: DataGoFileCollector(
            kospo_spec, config, DailyWideGenerationNormalizer(KOSPO_WIDE_SCHEMA)
        ),
        "ewp": lambda: EwpTrainingDataCollector(config, ewp_spec),
        "iwest": lambda: DataGoFileCollector(
            iwest_spec, config, DailyWideGenerationNormalizer(IWEST_WIDE_SCHEMA)
        ),
        "kma": lambda: KmaAsosHourlyCollector(config),
        "komipo": lambda: KomipoRenewableCollector(config),
    }
