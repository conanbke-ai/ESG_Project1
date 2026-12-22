from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch

from solar_forecast import cli
from solar_forecast.collectors.contracts import CollectionResult


class CollectPartialManifestCliTest(TestCase):
    def check_collection(self, status, *, recorded=True, exit_code=None, shows_path=False):
        recorded_path = Path("/recorded path/from-service/collection_manifest.json") if recorded else None
        result = CollectionResult("koen", status, [Path("received.csv")], 24, "summary")
        run = SimpleNamespace(results=[result], manifest_path=recorded_path)
        fake_service = SimpleNamespace(run=lambda: [result], run_with_manifest=lambda: run)
        stdout, stderr = StringIO(), StringIO()

        with patch.object(cli, "CollectionService", return_value=fake_service):
            with redirect_stdout(stdout), redirect_stderr(stderr):
                args = ["collect", "--sources", "koen", "--start-date", "2026-01-01"]
                if exit_code is None:
                    cli.main(args)
                else:
                    with self.assertRaises(SystemExit) as exc:
                        cli.main(args)
                    self.assertEqual(exc.exception.code, exit_code)

        self.assertEqual(stdout.getvalue(), f"koen: {status} (1 files, 24 rows) summary\n")
        self.assertEqual(stderr.getvalue(), f"{recorded_path}\n" if shows_path else "")

    def test_partial_with_manifest(self):
        self.check_collection("partial", exit_code=1, shows_path=True)

    def test_partial_without_manifest(self):
        self.check_collection("partial", recorded=False, exit_code=1)

    def test_complete(self):
        self.check_collection("downloaded")

    def test_failed(self):
        self.check_collection("failed", exit_code=1)
