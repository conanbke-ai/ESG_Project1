"""Read and project a Silver generation CSV with an injected identity policy."""

from __future__ import annotations

from collections.abc import Callable, Iterable
from pathlib import Path

import pandas as pd


def read_generation_partition_projection(
    path: Path,
    columns: Iterable[str],
    *,
    resolve_identity: Callable[[pd.DataFrame], pd.DataFrame],
) -> pd.DataFrame:
    """Keep the optional generator label available before applying the final projection."""
    selected = list(columns)
    accepted_columns = {*selected, "unit"}
    frame = pd.read_csv(path, usecols=lambda column: column in accepted_columns)
    missing = set(selected) - set(frame.columns)
    if missing:
        raise ValueError(f"Generation partition columns are missing: {sorted(missing)}")
    return resolve_identity(frame)[selected]
