import gzip

import pytest

from solar_forecast.pipeline.dataset import DatasetLoadPolicy, DatasetRepository


def test_inclusive_cutoff_on_plain_and_gzip_without_leaking_filter_column(tmp_path):
    first = tmp_path / "a.csv"
    first.write_text("observed_at,kw\n2025-01-01 00:00:00,10\n2025-01-01 01:00:00,20\n", encoding="utf-8")
    second = tmp_path / "b.csv.gz"
    with gzip.open(second, "wt", encoding="utf-8") as stream:
        stream.write("observed_at,kw\n2025-01-01T01:00:00,25\n2025-01-01T02:00:00,30\n")
    repo = DatasetRepository(tmp_path)
    assert repo.training_files(tmp_path) == repo._training_files(tmp_path) == [first, second]
    _, frame, report = repo.load_training_frame(
        tmp_path, columns=["kw"], numeric_columns=["kw"],
        timestamp_upper_bound=("observed_at", "2025-01-01 01:00:00"),
        policy=DatasetLoadPolicy(chunk_rows=1),
    )
    assert frame.columns.tolist() == ["kw"]
    assert frame["kw"].tolist() == [10.0, 20.0, 25.0]
    assert (report.files, report.scanned_rows, report.retained_rows) == (2, 4, 3)
    _, unchanged, _ = repo.load_training_frame(tmp_path, columns=["kw"], numeric_columns=[])
    assert unchanged["kw"].tolist() == [10, 20, 25, 30]


@pytest.mark.parametrize("value", ["2025-01-01T00:00:00Z", "2025-01-01T00:00:00+09:00", "not-a-time", ""])
def test_invalid_or_timezone_aware_observations_are_rejected(tmp_path, value):
    source = tmp_path / "time.csv"
    source.write_text(f"observed_at,kw\n2025-01-01 00:00:00,10\n{value},20\n", encoding="utf-8")
    with pytest.raises(ValueError, match="timezone-naive"):
        DatasetRepository(tmp_path).load_training_frame(
            source, columns=["kw"], numeric_columns=[], timestamp_upper_bound=("observed_at", "2025-01-01 01:00:00"),
        )


def test_timezone_aware_bound_is_rejected_before_reading_csv(tmp_path):
    source = tmp_path / "time.csv"
    source.write_text("observed_at,kw\n2025-01-01 00:00:00,10\n", encoding="utf-8")
    with pytest.raises(ValueError, match="timezone-naive local upper bound"):
        DatasetRepository(tmp_path).load_training_frame(
            source, columns=["kw"], numeric_columns=[], timestamp_upper_bound=("observed_at", "2025-01-01T01:00:00+09:00"),
        )
