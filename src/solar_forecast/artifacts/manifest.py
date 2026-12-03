"""Compatibility alias for the original module path."""

import sys

from solar_forecast.infrastructure import artifact_store as _implementation

sys.modules[__name__] = _implementation
