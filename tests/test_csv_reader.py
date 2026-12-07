from unittest.mock import Mock

import pandas as pd
import pytest

from solar_forecast.infrastructure.csv_reader import read_csv_with_fallback


@pytest.mark.parametrize("encoding", ["utf-8-sig", "utf-8", "cp949"])
def test_csv_reader_keeps_korean_labels_and_read_options(tmp_path, encoding):
    csv_path = tmp_path / "generation.csv"
    original = "호기,발전량,비고\n한글,12,보존\n".encode(encoding)
    csv_path.write_bytes(original)

    result = read_csv_with_fallback(csv_path, index_col="호기", usecols=["호기", "발전량"])

    assert list(result.columns) == ["발전량"]
    assert result.loc["한글", "발전량"] == 12
    assert csv_path.read_bytes() == original


def test_csv_reader_reports_all_encoding_failures(tmp_path):
    csv_path = tmp_path / "invalid.csv"
    csv_path.write_bytes(b"\xff")
    with pytest.raises(ValueError, match="Unable to decode CSV") as error:
        read_csv_with_fallback(csv_path)
    assert isinstance(error.value.__cause__, UnicodeDecodeError)


def test_csv_reader_does_not_retry_missing_file(tmp_path, monkeypatch):
    read_csv = Mock(side_effect=FileNotFoundError("missing"))
    monkeypatch.setattr(pd, "read_csv", read_csv)
    csv_path = tmp_path / "missing.csv"

    with pytest.raises(FileNotFoundError, match="missing"):
        read_csv_with_fallback(csv_path)

    read_csv.assert_called_once_with(csv_path, encoding="utf-8-sig", index_col=None)


def test_legacy_csv_reader_names_still_share_one_implementation():
    from solar_forecast.collectors import normalization
    from solar_forecast.features import service

    assert normalization.read_csv_with_fallback is read_csv_with_fallback
    assert service.read_csv_with_fallback is read_csv_with_fallback
