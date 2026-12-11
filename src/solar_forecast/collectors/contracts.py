"""수집기 인터페이스와 수집 결과 데이터 계약."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Protocol


INCOMPLETE_COLLECTION_STATUSES = frozenset({"failed", "partial", "configuration_required", "unsupported"})


@dataclass(frozen=True)
class NormalizationOutcome:
    source: Path
    status: Literal["completed", "empty", "failed"]
    rows: int = 0
    destination: Path | None = None
    error: str | None = None

    def as_dict(self) -> dict[str, str | int | None]:
        return {
            "source": str(self.source),
            "status": self.status,
            "rows": self.rows,
            "destination": str(self.destination) if self.destination else None,
            "error": self.error,
        }


@dataclass(frozen=True)
class MonthlyCollectionOutcome:
    year: int
    month: int
    status: Literal["received", "no_export", "conflict", "scope_unverified", "failed", "not_attempted"]
    path: Path | None = None
    preserved_path: Path | None = None
    preserved_sha256: str | None = None
    archived_sha256: str | None = None
    error: str | None = None
    scope_issue: str | None = None
    observed_start: str | None = None
    observed_end: str | None = None

    def as_dict(self) -> dict[str, str | int | None]:
        return {
            "month": f"{self.year:04d}-{self.month:02d}", "status": self.status,
            "path": str(self.path) if self.path is not None else None,
            "preserved_path": str(self.preserved_path) if self.preserved_path is not None else None,
            "preserved_sha256": self.preserved_sha256, "archived_sha256": self.archived_sha256,
            "error": self.error,
            **({"scope_issue": self.scope_issue, "observed_start": self.observed_start,
                "observed_end": self.observed_end} if self.scope_issue is not None else {}),
        }


@dataclass(frozen=True)
class CollectionResult:
    source: str
    status: str
    files: list[Path] = field(default_factory=list)
    rows: int = 0
    message: str = ""
    normalization: tuple[NormalizationOutcome, ...] = ()
    monthly_collection: tuple[MonthlyCollectionOutcome, ...] = ()


class Collector(Protocol):
    name: str

    def collect(self) -> CollectionResult: ...
