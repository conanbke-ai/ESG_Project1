"""Read-only Gold boundary tests; synthetic CSV and metadata, never model fitting."""
import csv
import gzip
from hashlib import sha256
import json
from pathlib import Path

import pytest
from test_feature_manifest_writer import fixture as builder_fixture

from solar_forecast.datasets.gold_audit import audit_gold_dataset


COLUMNS = ["plant_id", "timestamp", "company", "region", "plant", "energy_source",
           "quality_train_eligible", "f0", "f1", "generation_mwh"]


def _write(path, rows, columns=COLUMNS):
    path.parent.mkdir(parents=True, exist_ok=True)
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "wt", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(columns)
        writer.writerows(rows)


@pytest.fixture
def gold(tmp_path):
    rows = [[f"a:{plant}", f"2024-01-01 {hour:02}:00:00", "a", "제주", plant,
             "solar", "True", str(hour), "", str(hour / 2)]
            for plant in ["신풍리", "용수리"] for hour in range(3)]
    dataset = tmp_path / "gold.csv.gz"
    part = tmp_path / "parts/company=a/year=2024/part.csv.gz"
    _write(dataset, rows)
    # A different export order must not change equality or cardinality.
    _write(part, rows[::-1])
    manifest = {"contract": "solar-model-ready-manifest.v1", "schema_version": 1,
                "dataset": str(dataset), "partitioned_dataset": {"directory": str(tmp_path / "parts"),
                    "files": [{"path": str(part), "company": "a", "year": 2024,
                               "rows": len(rows), "bytes": part.stat().st_size}]},
                "target": "generation_mwh", "features": ["f0", "f1"],
                "rows": 6, "plants": 2, "start": "2024-01-01T00:00:00", "end": "2024-01-01T02:00:00",
                "preprocessing_contract": "solar-observed-preprocessing.v2",
                "training_eligibility": {"training_eligible_rows": 6, "by_energy_source": {
                    "solar": {"retained_rows": 6, "training_eligible_rows": 6}}}}
    mp = tmp_path / "model_ready_manifest.json"
    mp.write_text(json.dumps(manifest), encoding="utf-8")
    return tmp_path, mp, manifest, dataset, part, rows


def _audit(gold):
    root, path, *_ = gold
    return audit_gold_dataset(path, project_root=root, batch_rows=2)


def _update_manifest(gold):
    _, mp, manifest, _, part, _ = gold
    manifest["partitioned_dataset"]["files"][0]["bytes"] = part.stat().st_size
    mp.write_text(json.dumps(manifest), encoding="utf-8")


def _codes(report):
    return {item["code"] for item in report["issues"]}


def test_all_fields_keys_order_independent_and_original_bytes_untouched(gold):
    root = gold[0]
    before = {p: (sha256(p.read_bytes()).hexdigest(), p.stat().st_mtime_ns)
              for p in root.rglob("*") if p.is_file()}
    report = _audit(gold)
    assert report["status"] == "PASS"
    assert report["plants"] == 2
    assert report["dataset"]["rows"] == 6
    assert report["dataset"]["numeric_missing"] == {"f1": 6}
    assert set(report["comparison"].values()) == {0}
    assert report["model_performance_verified"] is False
    assert report["manifest"]["build_time_content_hashes_available"] is False
    assert before == {p: (sha256(p.read_bytes()).hexdigest(), p.stat().st_mtime_ns) for p in before}
    assert set(p for p in root.rglob("*") if p.is_file()) == set(before)


def test_same_keys_same_rows_but_changed_feature_detected(gold):
    rows = [list(row) for row in gold[-1]]
    rows[0][-3] = "9"
    _write(gold[4], rows)
    _update_manifest(gold)
    report = _audit(gold)
    assert "export_content_mismatch" in _codes(report)
    assert report["comparison"]["field_mismatch_rows"] == 1


def test_duplicate_across_insert_batches_is_not_hidden(gold):
    rows = gold[-1]
    _write(gold[4], [*rows, rows[0]])
    _update_manifest(gold)
    report = _audit(gold)
    assert "duplicate_plant_timestamp" in _codes(report)
    assert report["partitions"][0]["duplicate_keys"] == 1
    assert "partition_total_rows_mismatch" in _codes(report)


@pytest.mark.parametrize("field,value,code", [
    ("rows", 99, "manifest_rows_mismatch"),
    ("plants", 99, "manifest_plants_mismatch"),
    ("end", "2024-01-01T03:00:00", "manifest_end_mismatch"),
])
def test_manifest_claims_checked_against_actual(gold, field, value, code):
    gold[2][field] = value
    _update_manifest(gold)
    assert code in _codes(_audit(gold))


def test_partition_row_byte_and_label_claims_checked(gold):
    m = gold[2]["partitioned_dataset"]["files"][0]
    m.update(rows=7, bytes=1, company="other")
    gold[1].write_text(json.dumps(gold[2]), encoding="utf-8")
    assert {"partition_bytes_mismatch", "partition_rows_mismatch", "manifest_partition_label_mismatch"} <= _codes(_audit(gold))


def test_unlisted_partition_cannot_silently_enter_training(gold):
    _write(gold[0] / "parts/company=a/year=2024/unlisted.csv", gold[-1][:1])
    assert "partition_inventory_mismatch" in _codes(_audit(gold))


def test_declared_energy_population_is_checked_from_actual_keys(gold):
    gold[2]["training_eligibility"]["by_energy_source"]["solar"]["retained_plants"] = 99
    _update_manifest(gold)
    result = _audit(gold)
    assert "manifest_energy_population_mismatch" in _codes(result)
    assert result["population_by_energy_source"]["solar"]["retained_plants"] == 2


def test_negative_target_cannot_be_marked_training_eligible(gold):
    rows = [list(row) for row in gold[-1]]
    rows[0][-1] = "-1"
    _write(gold[3], rows)
    _write(gold[4], rows)
    _update_manifest(gold)
    assert "invalid_eligible_target" in _codes(_audit(gold))


def test_nonfinite_features_are_reported_without_rewriting_frozen_missing_policy(gold):
    rows = [list(row) for row in gold[-1]]
    rows[0][-3] = "inf"
    _write(gold[3], rows)
    _write(gold[4], rows)
    _update_manifest(gold)
    result = _audit(gold)
    assert result["status"] == "PASS"
    assert result["dataset"]["numeric_nonfinite"] == {"f0": 1}
    with gzip.open(gold[3], "rt", encoding="utf-8-sig") as stream:
        assert list(csv.reader(stream))[1][-3] == "inf"


def test_column_reordering_is_detected(gold):
    rows = [row[:-3] + [row[-2], row[-3], row[-1]] for row in gold[-1]]
    columns = COLUMNS[:-3] + ["f1", "f0", "generation_mwh"]
    _write(gold[4], rows, columns)
    _update_manifest(gold)
    assert "partition_schema_order_mismatch" in _codes(_audit(gold))


@pytest.mark.parametrize("timestamp", ["not-a-time", "2024-01-01T00:00:00+09:00", "2024-01-01T00:30:00"])
def test_invalid_aware_and_nonhourly_timestamps_rejected_without_conversion(gold, timestamp):
    rows = [list(row) for row in gold[-1]]
    rows[0][1] = timestamp
    _write(gold[3], rows)
    with pytest.raises(ValueError, match="timestamp"):
        _audit(gold)


def test_bad_column_count_fails_clearly(gold):
    _write(gold[4], [gold[-1][0][:-1]])
    with pytest.raises(ValueError, match="width"):
        _audit(gold)


def test_partition_path_escape_rejected_before_read(gold):
    gold[2]["partitioned_dataset"]["files"][0]["path"] = str(gold[0].parent / "outside.csv")
    gold[1].write_text(json.dumps(gold[2]), encoding="utf-8")
    with pytest.raises(ValueError, match="within the project"):
        _audit(gold)


def test_external_path_rejected_before_filesystem_resolution(gold, monkeypatch):
    from solar_forecast.datasets.gold_audit import _resolve
    root = gold[0].resolve()
    external = root.parent / "outside.csv"
    original = Path.resolve

    def guarded(path, *args, **kwargs):
        if path == external:
            raise AssertionError("External path must not be probed")
        return original(path, *args, **kwargs)

    monkeypatch.setattr(Path, "resolve", guarded)
    with pytest.raises(ValueError, match="within the project"):
        _resolve(root, str(external))
    with pytest.raises(ValueError, match="not URLs"):
        _resolve(root, "https://example.invalid/data.csv")

def test_single_and_partition_different_midnight_spelling_matches(gold):
    rows = [list(row) for row in gold[-1]]
    rows[0][1] = "2024-01-01"
    _write(gold[4], rows)
    _update_manifest(gold)
    assert _audit(gold)["status"] == "PASS"


def test_file_added_mid_audit_cannot_produce_pass(gold, monkeypatch):
    from solar_forecast.datasets import gold_audit

    scan = gold_audit._scan_file

    def add_file(*args):
        result = scan(*args)
        if args[1] == "dataset":
            _write(gold[4].parent / "extra.csv", gold[-1][:1])
        return result

    monkeypatch.setattr(gold_audit, "_scan_file", add_file)
    assert "input_changed_during_audit" in _codes(_audit(gold))


def test_cli_and_actual_gold_builder_round_trip(tmp_path, monkeypatch, capsys, builder_fixture):
    from solar_forecast import settings
    from solar_forecast.cli import main
    from solar_forecast.collectors.metadata import PlantMetadataCatalog
    from solar_forecast.features.service import NationwideModelDatasetBuilder

    weather, source, output = builder_fixture
    built = NationwideModelDatasetBuilder(weather, PlantMetadataCatalog([])).build(source, output)
    monkeypatch.setattr(settings, "PROJECT_ROOT", tmp_path)
    argv = ["audit-gold", "--manifest", str(built.manifest_path.relative_to(tmp_path)), "--json"]
    main(argv)
    payload = json.loads(capsys.readouterr().out)
    assert payload["status"] == "PASS"
    assert payload["dataset"]["rows"] == 48
    assert payload["training_performed"] is False
    _write(built.partitions_dir / "nested" / "unlisted.csv", [])
    with pytest.raises(SystemExit) as exc:
        main(argv)
    assert exc.value.code == 1
    assert "partition_inventory_mismatch" in _codes(json.loads(capsys.readouterr().out))


def test_cli_reports_bad_input_separately(tmp_path, monkeypatch, capsys):
    from solar_forecast import settings
    from solar_forecast.cli import main

    monkeypatch.setattr(settings, "PROJECT_ROOT", tmp_path)
    with pytest.raises(SystemExit) as exc:
        main(["audit-gold", "--manifest", "missing.json", "--json"])
    assert exc.value.code == 2
    assert json.loads(capsys.readouterr().out)["status"] == "ERROR"
