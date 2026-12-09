"""Compatibility imports for the previous SGIS boundary module path."""

from .sgis_boundaries import (
    BOUNDARY_LANDMARKS as BOUNDARY_LANDMARKS,
    EXPECTED_REGION_IDS as EXPECTED_REGION_IDS,
    BoundaryLandmark as BoundaryLandmark,
    ProvinceBoundaryError as ProvinceBoundaryError,
    REQUIRED_COMPONENT_SUFFIXES as REQUIRED_COMPONENT_SUFFIXES,
    SGIS_TO_ISO_REGION as SGIS_TO_ISO_REGION,
    SgisBoundarySource as SgisBoundarySource,
    SgisProvinceBoundaryConverter as SgisProvinceBoundaryConverter,
    geometry_contains_point as geometry_contains_point,
    validate_province_boundaries as validate_province_boundaries,
    verify_sgis_source_bundle as verify_sgis_source_bundle,
)

from .sgis_boundaries import __all__ as __all__
