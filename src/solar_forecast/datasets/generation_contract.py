"""Shared hourly generation columns and technology labels."""

GENERATION_COLUMNS = [
    "timestamp",
    "company",
    "plant_id",
    "plant",
    "unit",
    "energy_source",
    "generation_mwh",
    "capacity_mw",
    "tilt_deg",
    "latitude",
    "longitude",
    "address",
    "source_file",
]

GENERATION_CONTRACT_VERSION = "generation.hourly.v1"


def classify_energy_source(value: object) -> str:
    """Map public Korean generator labels to a stable technology contract."""

    name = str(value).strip().lower()
    if any(token in name for token in ("태양광", "solar", "photovoltaic", "pv")):
        return "solar"
    if any(token in name for token in ("풍력", "wind")):
        return "wind"
    if any(token in name for token in ("수력", "hydro")):
        return "hydro"
    if any(token in name for token in ("ess", "에너지저장", "energy storage")):
        return "storage"
    return "unknown"
