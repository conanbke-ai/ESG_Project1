"""Compatibility imports for the original regression metrics path."""

from solar_forecast.evaluation.regression_metrics import (
    REQUIRED_PREDICTION_COLUMNS,
    _group_metrics,
    aggregate_metrics,
    calculate_metrics,
    validate_predictions,
)

__all__ = [
    "REQUIRED_PREDICTION_COLUMNS",
    "aggregate_metrics",
    "calculate_metrics",
    "validate_predictions",
]
