from datetime import date
import json

from solar_forecast.collectors import CollectionConfig, CollectionService
from solar_forecast.collectors import service
from solar_forecast.collectors.collector_factory import build_collector_factories
from solar_forecast.collectors.contracts import CollectionResult


def _config(tmp_path, sources=("koen", "kospo", "ewp", "iwest", "kma", "komipo")):
    return CollectionConfig(
        start_date=date(2026, 1, 1), end_date=date(2026, 1, 2),
        sources=sources, output_dir=tmp_path / "raw", standardized_output_dir=tmp_path / "silver",
    )


def test_default_factory_preserves_all_active_adapters(tmp_path):
    factories = build_collector_factories(_config(tmp_path))
    assert tuple(factories) == ("koen", "kospo", "ewp", "iwest", "kma", "komipo")
    # Constructor checks only, no live collector runs.
    assert [type(factory()).__name__ for factory in factories.values()] == [
        "KoenHomepageCollector", "DataGoFileCollector", "EwpTrainingDataCollector",
        "DataGoFileCollector", "KmaAsosHourlyCollector", "KomipoRenewableCollector",
    ]


def test_injected_factories_preserve_order_and_run_artifact_roles(tmp_path, monkeypatch):
    config = _config(tmp_path, ("two", "unknown", "one", "failed"))
    calls = []
    original = config.output_dir / "original.csv"
    converted = config.standardized_output_dir / "converted.csv"
    for path in (original, converted):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("timestamp,value\n2026-01-01,1\n", encoding="utf-8")

    def capture_error(path, error, *, stage):
        calls.append(("error", path.name, str(error), stage))

    class FixtureCollector:
        def __init__(self, name, path):
            self.name = name
            self.path = path
            calls.append(("init", name))

        def collect(self):
            calls.append(("collect", self.name))
            if self.path is None:
                raise ValueError("synthetic failure")
            return CollectionResult(self.name, "ok", [self.path], rows=1)

    def unexpected(_):
        raise AssertionError("default factories should not be consulted")

    monkeypatch.setattr(service, "build_collector_factories", unexpected)
    monkeypatch.setattr(service, "load_local_env", lambda: calls.append(("env",)))
    monkeypatch.setattr(service, "write_error_report", capture_error)
    runner = CollectionService(config, factories={
        "one": lambda: FixtureCollector("one", original),
        "two": lambda: FixtureCollector("two", converted),
        "failed": lambda: FixtureCollector("failed", None),
    })
    assert calls == []
    run = runner.run_with_manifest()
    assert calls == [
        ("env",), ("init", "two"), ("collect", "two"), ("init", "one"), ("collect", "one"),
        ("init", "failed"), ("collect", "failed"),
        ("error", "failed", "synthetic failure", "collection:failed"),
    ]
    assert [(r.source, r.status) for r in run.results] == [
        ("two", "ok"), ("unknown", "unsupported"), ("one", "ok"), ("failed", "failed"),
    ]
    manifest = json.loads(run.manifest_path.read_text(encoding="utf-8"))
    assert [artifact["role"] for artifact in manifest["file_artifacts"]] == [
        "standardized_silver", "provider_original_bronze",
    ]
    assert [entry["source"] for entry in manifest["results"]] == list(config.sources)
    assert original.read_text(encoding="utf-8") == converted.read_text(encoding="utf-8")
