"""Command-line presentation of training status and job contracts."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from solar_forecast.jobs.contracts import get_job_contract, job_contract_catalog, list_job_contracts


def run_status(*, project_root: Path) -> None:
    lock = project_root / "artifacts" / ".training.lock"
    print(f"Training active: {lock.read_text(encoding='utf-8')}" if lock.exists() else "No training job is active")


def _run_jobs(args: argparse.Namespace) -> None:
    if args.json:
        print(json.dumps(job_contract_catalog(), ensure_ascii=False, indent=2))
        return
    print("Runnable job boundaries")
    for contract in list_job_contracts():
        readiness = "worker-ready" if contract.worker_ready else "readiness-check"
        outputs = ", ".join(output.name for output in contract.outputs) or "none"
        print(f"- {contract.job_id} [{readiness}]")
        print(f"  command: {contract.command}")
        print(f"  outputs: {outputs}")
        print(f"  split: {contract.split_decision}")


def _run_job_contract(args: argparse.Namespace) -> None:
    try:
        contract = get_job_contract(args.job)
    except KeyError as exc:
        raise SystemExit(str(exc)) from exc
    print(json.dumps(contract.as_dict(), ensure_ascii=False, indent=2))

def run_audit_checkpoint(args: argparse.Namespace) -> None:
    """Return a read-only metadata report as JSON on stdout."""
    from solar_forecast.models.checkpoint_audit import audit_checkpoint_config
    from solar_forecast.settings import PROJECT_ROOT

    try:
        result = audit_checkpoint_config(Path(args.config), project_root=PROJECT_ROOT)
    except (OSError, TypeError, KeyError, ValueError) as exc:
        print(json.dumps({"checkpoint_status": "ERROR", "error": str(exc)}, ensure_ascii=False))
        raise SystemExit(2) from exc
    print(json.dumps(result, ensure_ascii=False, indent=2))

def run_storage_layout(args: argparse.Namespace, *, project_root: Path) -> None:
    """Describe default paths without accessing data or artifacts."""
    from solar_forecast.jobs.storage_layout import build_storage_layout_catalog

    try:
        result = build_storage_layout_catalog(project_root, args.path)
    except (OSError, RuntimeError, ValueError) as exc:
        raise SystemExit(f"storage-layout: {exc}") from exc
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return
    print("Default storage layout (read-only; no integrity/admission checks)")
    query = result["query"]
    if query is not None:
        location = query["location"]
        classification = location["storage_id"] if location else query["classification"]
        print(f"{query['path']}: {classification}")
        return
    for location in result["locations"]:
        print(f"- {location['path']} [{location['layer']}; {location['owner']}]")
