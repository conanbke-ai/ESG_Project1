"""Compatibility alias for the original archive module path."""

import sys

from solar_forecast.datasets import archive_standardizer as _implementation

sys.modules[__name__] = _implementation
