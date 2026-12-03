"""Compatibility alias for the original module path."""

import sys

from . import plant_metadata as _implementation

sys.modules[__name__] = _implementation
