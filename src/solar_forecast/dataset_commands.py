"""Command-line adapters for preparing and auditing solar datasets."""
from __future__ import annotations

import argparse
from pathlib import Path

from solar_forecast.collectors import KrcYeongamCandidateIntakeService
from solar_forecast.preparation import DataPreparationService


def run_prepare_data(args: argparse.Namespace) -> None:
    result = DataPreparationService(
        input_root=Path(args.input_root),
        weather_root=Path(args.weather_root),
        merged_source=Path(args.merged_source),
        output_dir=Path(args.output_dir),
        collected_generation_dir=(
            None
            if args.no_collected_downloads
            else Path(args.collected_generation_dir)
        ),
    ).run()
    print(
        f"Generation standardized: {len(result.generation.partitions)} files, "
        f"{result.generation.rows} hourly rows"
    )
    if result.collector_admission:
        print(
            f"Collector Silver admission: {result.collector_admission.accepted_count} accepted, "
            f"{result.collector_admission.rejected_count} rejected, "
            f"{result.collector_admission.accepted_rows} admitted rows"
        )
        print(f"Collector admission manifest: {result.collector_admission.manifest_path}")
    if result.candidate_intake:
        print(
            f"Candidate generation admitted to registry gate: "
            f"{result.candidate_intake.rows} rows, {result.candidate_intake.plants} plants "
            f"({result.candidate_intake.status})"
        )
    print(f"Generation manifest: {result.generation.manifest_path}")
    print(
        f"Model dataset: {result.model_dataset.path} "
        f"({result.model_dataset.rows} rows, {result.model_dataset.plants} plants)"
    )
    print(
        f"Quality report: {result.quality.report_path} "
        f"({result.quality.high_risk_plants} high, {result.quality.review_plants} review, "
        f"{result.quality.preprocessing_artifact_plants} preprocessing-artifact)"
    )
    print(
        f"Legacy pipeline audit: {result.legacy_quality.report_path} "
        f"({result.legacy_quality.preprocessing_artifact_plants} preprocessing-artifact)"
    )


def run_audit_candidate_data(args: argparse.Namespace) -> None:
    result = KrcYeongamCandidateIntakeService(
        source_dir=Path(args.source_dir),
        output_dir=Path(args.output_dir),
    ).run()
    accepted = sum(item.status == "accepted_for_generation_audit" for item in result.source_files)
    quarantined = len(result.source_files) - accepted
    print(
        f"Candidate intake: {result.rows} hourly rows, {result.plants} plants, "
        f"{accepted} accepted files, {quarantined} quarantined files"
    )
    print(f"Admission status: {result.status}")
    print(f"Candidate manifest: {result.manifest_path}")


def run_audit_gold(args: argparse.Namespace) -> None:
    """Compare already-built exports without writing a report file or training."""
    import csv
    import json

    from solar_forecast.settings import PROJECT_ROOT
    from solar_forecast.datasets.gold_audit import audit_gold_dataset

    try:
        report = audit_gold_dataset(Path(args.manifest), project_root=PROJECT_ROOT)
    except (OSError, KeyError, TypeError, ValueError, csv.Error, EOFError) as exc:
        if args.json:
            print(json.dumps({"status": "ERROR", "error": str(exc)}, ensure_ascii=False))
            raise SystemExit(2) from exc
        raise SystemExit(f"audit-gold: {exc}") from exc

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"Gold audit: {report['status']} "
              f"({report['dataset']['rows']} rows, {len(report['partitions'])} partitions)")
        for issue in report["issues"]:
            print(json.dumps(issue, ensure_ascii=False))
    if report["status"] != "PASS":
        raise SystemExit(1)

def run_audit_observed_splits(args: argparse.Namespace) -> None:
    """Print the historical target coverage of explicitly bounded periods."""
    import json

    from solar_forecast.evaluation.observed_split_audit import audit_observed_csv, fixed_boundaries

    try:
        bounds, test_end = fixed_boundaries(
            args.train_end, args.validation_end, args.calibration_end, args.test_end, args.gap_hours,
        )
        report = audit_observed_csv(args.data, bounds, test_end)
    except (OSError, ValueError, OverflowError) as exc:
        raise SystemExit(f"audit-observed-splits: {exc}") from exc
    print(json.dumps(report, ensure_ascii=False, indent=2))
