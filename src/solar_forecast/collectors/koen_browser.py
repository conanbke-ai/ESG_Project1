from __future__ import annotations

import calendar
from dataclasses import dataclass
from datetime import date
import os
from pathlib import Path
import time

from solar_forecast.artifacts.manifest import sha256_file

from .contracts import MonthlyCollectionOutcome
from .koen_dates import KoenDateEvidence, inspect_requested_month
from .naming import build_solar_download_filename


class KoenOriginalConflict(RuntimeError):
    """A new export differs from the original already archived for this name."""

    def __init__(
        self, message: str, *, archived: Path, archived_sha256: str,
        preserved: Path, preserved_sha256: str,
    ):
        super().__init__(message)
        self.archived = archived
        self.archived_sha256 = archived_sha256
        self.preserved = preserved
        self.preserved_sha256 = preserved_sha256


class KoenUnverifiedMonth(RuntimeError):
    """The downloaded bytes do not establish the requested month."""

    def __init__(self, year: int, month: int, evidence: KoenDateEvidence, path: Path, digest: str):
        super().__init__(f"KOEN {year:04d}-{month:02d}: {evidence.issue}; original held at {path}")
        self.evidence = evidence
        self.path = path
        self.digest = digest


@dataclass(frozen=True)
class YearDownloadResult:
    months: tuple[MonthlyCollectionOutcome, ...]
    stopped_by: KoenOriginalConflict | KoenUnverifiedMonth | OSError | None = None

    @property
    def files(self) -> list[Path]:
        return [m.path for m in self.months if m.status == "received" and m.path is not None]


class KoenBrowserDownloader:
    """Selenium adapter for KOEN's monthly generation download screen."""

    page_url = "https://www.koenergy.kr/kosep/gv/nf/dt/nfdt21/main.do"

    def __init__(
        self,
        output_root: Path,
        *,
        downloaded_on: date | None = None,
        overwrite: bool = False,
    ):
        self.output_root = output_root / "한국남동발전"
        self.downloaded_on = downloaded_on or date.today()
        self.overwrite = overwrite

    def download_year(
        self, year: int, *, start_month: int = 1, end_month: int = 12, max_retry: int = 3
    ) -> list[Path]:
        result = self.download_year_result(year, start_month=start_month, end_month=end_month, max_retry=max_retry)
        if result.stopped_by is not None:
            raise result.stopped_by
        return result.files

    def download_year_result(
        self, year: int, *, start_month: int = 1, end_month: int = 12, max_retry: int = 3,
    ) -> YearDownloadResult:
        if not 1 <= start_month <= end_month <= 12:
            raise ValueError("months must satisfy 1 <= start_month <= end_month <= 12")
        self.output_root.mkdir(parents=True, exist_ok=True)
        year_dir = self.output_root / str(year)
        year_dir.mkdir(parents=True, exist_ok=True)
        driver = self._build_driver()
        outcomes: list[MonthlyCollectionOutcome] = []
        stopped_by: KoenOriginalConflict | KoenUnverifiedMonth | OSError | None = None
        try:
            self._open(driver)
            for month in range(start_month, end_month + 1):
                if stopped_by is not None:
                    outcomes.append(MonthlyCollectionOutcome(year, month, "not_attempted"))
                    continue
                try:
                    output = self._download_month(driver, year_dir, year, month, max_retry)
                except KoenOriginalConflict as exc:
                    stopped_by = exc
                    outcomes.append(MonthlyCollectionOutcome(
                        year, month, "conflict", path=exc.archived,
                        preserved_path=exc.preserved, preserved_sha256=exc.preserved_sha256,
                        archived_sha256=exc.archived_sha256, error=str(exc),
                    ))
                except KoenUnverifiedMonth as exc:
                    stopped_by = exc
                    outcomes.append(MonthlyCollectionOutcome(
                        year, month, "scope_unverified", preserved_path=exc.path,
                        preserved_sha256=exc.digest, error=str(exc), scope_issue=exc.evidence.issue,
                        observed_start=exc.evidence.observed_start, observed_end=exc.evidence.observed_end,
                    ))
                except OSError as exc:
                    stopped_by = exc
                    outcomes.append(MonthlyCollectionOutcome(year, month, "failed", error=str(exc)))
                else:
                    outcomes.append(MonthlyCollectionOutcome(
                        year, month, "received" if output is not None else "no_export", path=output,
                    ))
        finally:
            driver.quit()
        return YearDownloadResult(tuple(outcomes), stopped_by)

    def _build_driver(self):
        from selenium import webdriver

        options = webdriver.ChromeOptions()
        options.add_experimental_option("prefs", {
            "download.default_directory": str(self.output_root.resolve()),
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        })
        if os.getenv("KOEN_HEADLESS", "0") == "1":
            options.add_argument("--headless=new")
        return webdriver.Chrome(options=options)

    def _open(self, driver) -> None:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.support.ui import WebDriverWait

        driver.get(self.page_url)
        WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "strDateS")))

    def _download_month(self, driver, year_dir: Path, year: int, month: int, max_retry: int) -> Path | None:
        from selenium.webdriver.common.by import By

        start_date = f"{year}{month:02d}01"
        end_date = f"{year}{month:02d}{calendar.monthrange(year, month)[1]:02d}"
        destination = year_dir / build_solar_download_filename(
            "한국남동발전(주)",
            f"월간통합_{year}{month:02d}",
            self.downloaded_on,
        )
        for _ in range(max_retry):
            try:
                driver.execute_script("document.getElementById('strDateS').value=arguments[0]", start_date)
                driver.execute_script("document.getElementById('strDateE').value=arguments[0]", end_date)
                driver.find_element(By.XPATH, "//a[contains(@href, 'goSubmit') or contains(text(),'조회')]").click()
                time.sleep(3)
                before = set(self.output_root.glob("*.csv"))
                driver.execute_script("goCsvDown();")
                downloaded = self._wait_for_csv(before)
            except Exception:
                time.sleep(2)
                continue
            # An archive write failure is not a browser retry. Leave the new
            # bytes recoverable and report the failure to the caller.
            if downloaded is not None:
                evidence = inspect_requested_month(downloaded, year, month)
                if evidence.issue is not None:
                    self._hold_unverified_month(downloaded, destination, year, month, evidence)
                return self._move_original(downloaded, destination)
        return None

    def _hold_unverified_month(
        self, source: Path, destination: Path, year: int, month: int, evidence: KoenDateEvidence,
    ) -> None:
        digest = sha256_file(source)
        held = destination.with_suffix(f".scope.{digest}.csv.pending")
        try:
            os.link(source, held)
        except FileExistsError:
            if sha256_file(held) != digest:
                # Preserve the incoming file and fail closed if the hold path is damaged.
                raise OSError(f"KOEN scope hold has different bytes: {held}; incoming retained at {source}")
        source.unlink()
        raise KoenUnverifiedMonth(year, month, evidence, held, digest)

    def _wait_for_csv(self, before: set[Path], timeout: int = 30) -> Path | None:
        deadline = time.time() + timeout
        while time.time() < deadline:
            candidates = [path for path in self.output_root.glob("*.csv") if path not in before]
            if candidates and not list(self.output_root.glob("*.crdownload")):
                return max(candidates, key=lambda path: path.stat().st_mtime)
            time.sleep(1)
        return None

    def _move_original(self, source: Path, destination: Path) -> Path:
        """Move provider bytes unchanged; encoding conversion belongs to Silver."""

        destination.parent.mkdir(parents=True, exist_ok=True)
        if self.overwrite:
            source.replace(destination)
            return destination

        # Incoming and archive paths are in the same download tree. Publish
        # without replacing an original that another run has just saved.
        try:
            os.link(source, destination)
        except FileExistsError:
            incoming_hash = sha256_file(source)
            archived_hash = sha256_file(destination)
            if archived_hash != incoming_hash:
                # Keep distinct bytes beside the original, but outside the
                # *.csv scans used by the standardizer and admission pipeline.
                pending = destination.with_suffix(f".{incoming_hash}.csv.pending")
                try:
                    os.link(source, pending)
                except FileExistsError:
                    if sha256_file(pending) != incoming_hash:
                        raise KoenOriginalConflict(
                            f"KOEN pending export has different bytes: {pending}; "
                            f"incoming export retained at {source}",
                            archived=destination, archived_sha256=archived_hash,
                            preserved=source, preserved_sha256=incoming_hash,
                        )
                source.unlink()
                raise KoenOriginalConflict(
                    f"KOEN export has different bytes for {destination}; "
                    f"new original retained for review at {pending}",
                    archived=destination, archived_sha256=archived_hash,
                    preserved=pending, preserved_sha256=incoming_hash,
                )
        source.unlink()
        return destination


def download_solar_data(
    base_path: str, year: int, max_retry: int = 3, start_month: int = 1, end_month: int = 12
):
    """Compatibility facade for the former root-level automation function."""
    return KoenBrowserDownloader(Path(base_path)).download_year(
        year, start_month=start_month, end_month=end_month, max_retry=max_retry
    )
