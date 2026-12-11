from datetime import date
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from types import ModuleType, SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from solar_forecast.collectors import koen_browser
from solar_forecast.collectors.naming import build_solar_download_filename


class KoenOriginalRetryTest(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.downloaded_on = date(2026, 12, 10)
        self.downloader = koen_browser.KoenBrowserDownloader(
            self.root, downloaded_on=self.downloaded_on
        )
        self.downloader.output_root.mkdir()
        self.destination = self.downloader.output_root / '2026' / build_solar_download_filename(
            '한국남동발전(주)', '월간통합_202611', self.downloaded_on
        )
        self.destination.parent.mkdir()
        self.incoming = self.downloader.output_root / 'provider.csv'
        self.old = '발전구분,호기,일자\n해창만,1,2026-11-01\n'.encode('cp949')
        self.new = '발전구분,호기,일자\n해창만,2,2026-11-01\n'.encode('cp949')

    def download(self, payload, downloader=None):
        downloader = downloader or self.downloader
        driver = Mock()
        selenium_by = ModuleType('selenium.webdriver.common.by')
        selenium_by.By = SimpleNamespace(XPATH='xpath')
        self.incoming.write_bytes(payload)
        with (
            patch.dict('sys.modules', {selenium_by.__name__: selenium_by}),
            patch.object(downloader, '_build_driver', return_value=driver),
            patch.object(downloader, '_open'),
            patch.object(downloader, '_wait_for_csv', return_value=self.incoming) as wait,
            patch.object(koen_browser.time, 'sleep'),
        ):
            try:
                result = downloader.download_year(2026, start_month=11, end_month=11)
            finally:
                driver.quit.assert_called_once()
                wait.assert_called_once()
        return result

    def test_first_download_and_identical_retry_keep_one_original(self):
        self.assertEqual(self.download(self.old), [self.destination])
        self.assertEqual(self.download(self.old), [self.destination])
        self.assertEqual(self.destination.read_bytes(), self.old)
        self.assertEqual(list(self.destination.parent.iterdir()), [self.destination])
        self.assertFalse(self.incoming.exists())

    def test_changed_same_month_rows_preserve_both_and_report_conflict(self):
        self.download(self.old)
        for _ in range(2):
            with self.assertRaisesRegex(RuntimeError, 'KOEN.*different'):
                self.download(self.new)
        self.assertEqual(self.destination.read_bytes(), self.old)
        self.assertEqual(list(self.downloader.output_root.rglob('*.csv')), [self.destination])
        digest = sha256(self.new).hexdigest()
        staged = self.destination.with_suffix(f'.{digest}.csv.pending')
        self.assertEqual(staged.read_bytes(), self.new)
        self.assertEqual(len(list(self.destination.parent.iterdir())), 2)
        self.assertFalse(self.incoming.exists())

    def test_explicit_overwrite_keeps_existing_contract(self):
        self.download(self.old)
        downloader = koen_browser.KoenBrowserDownloader(
            self.root, downloaded_on=self.downloaded_on, overwrite=True
        )
        self.assertEqual(self.download(self.new, downloader), [self.destination])
        self.assertEqual(self.destination.read_bytes(), self.new)

    def test_failed_publication_keeps_incoming_bytes(self):
        self.destination.write_bytes(self.old)
        with patch.object(koen_browser.os, 'link', side_effect=PermissionError('blocked')):
            with self.assertRaises(PermissionError):
                self.download(self.new)
        self.assertEqual(self.incoming.read_bytes(), self.new)
        self.assertEqual(self.destination.read_bytes(), self.old)

    def test_pending_name_collision_does_not_overwrite_either_copy(self):
        self.download(self.old)
        digest = sha256(self.new).hexdigest()
        pending = self.destination.with_suffix(f'.{digest}.csv.pending')
        pending.write_bytes(b'unexpected existing bytes')

        with self.assertRaisesRegex(RuntimeError, 'KOEN pending export'):
            self.download(self.new)

        self.assertEqual(self.destination.read_bytes(), self.old)
        self.assertEqual(pending.read_bytes(), b'unexpected existing bytes')
        self.assertEqual(self.incoming.read_bytes(), self.new)
