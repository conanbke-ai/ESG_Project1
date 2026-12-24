"""Compose the public dashboard builder with the default analysis adapter."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from .dashboard_publisher import DashboardBuildResult, DashboardPublisher
from .model_analytics import ModelAnalyticsService


def _build_model_analysis(project_root: Path) -> dict[str, Any]:
    return ModelAnalyticsService(project_root).build()


class DashboardBuilder(DashboardPublisher):
    """Keep the public constructor and supply the default analysis adapter."""

    def __init__(
        self,
        project_root: Path,
        output_dir: Path | None = None,
        *,
        build_model_analysis: Callable[[Path], dict[str, Any]] | None = None,
    ):
        super().__init__(
            project_root,
            output_dir,
            build_model_analysis=(
                _build_model_analysis if build_model_analysis is None else build_model_analysis
            ),
        )


__all__ = ["DashboardBuildResult", "DashboardBuilder"]
