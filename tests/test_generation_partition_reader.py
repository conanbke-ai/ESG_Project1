from __future__ import annotations

from unittest.mock import Mock

import pytest

from solar_forecast.collectors.identity import read_generation_partition
from solar_forecast.infrastructure.generation_partition_reader import (
    read_generation_partition_projection,
)


def test_read_before_projection_keeps_unit_and_injects_policy(tmp_path):
    path = tmp_path / "silver.csv"
    raw = "company,plant,unit,irrelevant\nkospo,신재생사업본부,부산철도태양광#2,ignored\n"
    path.write_text(raw, encoding="utf-8")
    resolver = Mock(side_effect=lambda frame: frame.assign(plant="mapped"))
    columns = (name for name in ("plant", "company"))

    projected = read_generation_partition_projection(
        path, columns, resolve_identity=resolver,
    )

    assert list(projected.columns) == ["plant", "company"]
    assert projected.to_dict("records") == [{"plant": "mapped", "company": "kospo"}]
    selected = resolver.call_args.args[0]
    assert list(selected.columns) == ["company", "plant", "unit"]
    assert selected["unit"].tolist() == ["부산철도태양광#2"]
    assert path.read_bytes() == raw.encode("utf-8")


@pytest.mark.parametrize(
    ("header", "row", "expected"),
    [
        ("company,plant,unit", "kospo,신재생사업본부,부산철도태양광#2", "부산철도 2"),
        ("company,plant", "kospo,신재생사업본부", "신재생사업본부"),
        ("company,plant,unit", "kospo,신재생사업본부,다른발전기", "신재생사업본부"),
    ],
)
def test_legacy_reader_keeps_existing_identity_rules(tmp_path, header, row, expected):
    path = tmp_path / "silver.csv"
    raw = f"{header}\n{row}\n"
    path.write_text(raw, encoding="utf-8")
    assert read_generation_partition(path, ["company", "plant"])["plant"].tolist() == [expected]
    assert path.read_bytes() == raw.encode("utf-8")


def test_missing_requested_columns_fail_before_identity_resolution(tmp_path):
    path = tmp_path / "silver.csv"
    path.write_text("company,unit\nkospo,example\n", encoding="utf-8")
    resolver = Mock()
    with pytest.raises(ValueError, match="Generation partition columns are missing:.*plant"):
        read_generation_partition_projection(
            path, ["company", "plant"], resolve_identity=resolver,
        )
    resolver.assert_not_called()
