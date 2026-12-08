import codecs
import hashlib
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from solar_forecast.collectors import csv_artifacts
from solar_forecast.infrastructure import csv_storage


class CsvStorageCompatibility(unittest.TestCase):
    def test_existing_imports_share_the_same_implementation(self):
        from solar_forecast.collectors import normalization, service
        for name in ("CsvArtifactAudit", "inspect_csv_artifact", "write_standardized_csv"):
            self.assertIs(getattr(csv_artifacts, name), getattr(csv_storage, name))
        self.assertIs(service.inspect_csv_artifact, csv_storage.inspect_csv_artifact)
        self.assertIs(normalization.write_standardized_csv, csv_storage.write_standardized_csv)

    def test_audit_keeps_korean_encodings_and_hashes(self):
        with tempfile.TemporaryDirectory() as tmp:
            file = Path(tmp) / "원본.csv"
            for data, expected in (
                ("발전소\n진주\n".encode("utf-8"), "utf-8"),
                ("발전소\n진주\n".encode("utf-8-sig"), "utf-8-sig"),
                ("발전소\n진주\n".encode("cp949"), "cp949"),
                (b"plant\n\xff\n", "unknown"),
            ):
                with self.subTest(expected=expected):
                    file.write_bytes(data)
                    self.assertEqual(csv_storage.inspect_csv_artifact(file).as_dict(), {
                        "path": str(file), "encoding": expected,
                        "byte_order_mark": expected == "utf-8-sig",
                        "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest(),
                    })
                    self.assertEqual(file.read_bytes(), data)

    def test_standardized_csv_keeps_destination_and_utf8_bom(self):
        with tempfile.TemporaryDirectory() as tmp:
            dst = Path(tmp) / "silver" / "발전량.csv"
            self.assertEqual(csv_storage.write_standardized_csv(pd.DataFrame({"발전소": ["진주"]}), dst), dst)
            self.assertEqual(dst.read_bytes(), codecs.BOM_UTF8 + f"발전소{os.linesep}진주{os.linesep}".encode())
            self.assertFalse(dst.with_suffix(".csv.part").exists())

    def test_failed_write_preserves_previous_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            dst = Path(tmp) / "output.csv"
            dst.write_bytes(b"previous")
            with patch.object(pd.DataFrame, "to_csv", side_effect=OSError("synthetic write failure")):
                with self.assertRaises(OSError):
                    csv_storage.write_standardized_csv(pd.DataFrame(), dst)
            self.assertEqual(dst.read_bytes(), b"previous")
