"""Verify the requested KOEN month against the original CSV date column."""

import csv
from dataclasses import dataclass
from datetime import date
from pathlib import Path
import re


@dataclass(frozen=True)
class KoenDateEvidence:
    issue: str | None
    observed_start: str | None = None
    observed_end: str | None = None


def _scan(path: Path, year: int, month: int, encoding: str) -> KoenDateEvidence:
    first: date | None = None
    last: date | None = None
    invalid = False
    outside = False
    inside = False
    with path.open(encoding=encoding, newline="") as stream:
        rows = csv.reader(stream, strict=True)
        header = [field.strip() for field in next(rows, [])]
        if header.count("일자") != 1:
            return KoenDateEvidence("missing_or_ambiguous_date_column")
        index = header.index("일자")
        try:
            for row in rows:
                if not row or all(not field.strip() for field in row):
                    continue
                # KOEN may append one undeclared empty field after the last hour.
                if len(row) != len(header) and not (len(row) == len(header) + 1 and not row[-1].strip()):
                    invalid = True
                    continue
                raw = row[index].strip()
                if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw):
                    invalid = True
                    continue
                try:
                    value = date.fromisoformat(raw)
                except ValueError:
                    invalid = True
                    continue
                first = min(first, value) if first is not None else value
                last = max(last, value) if last is not None else value
                matches = (value.year, value.month) == (year, month)
                inside |= matches
                outside |= not matches
        except csv.Error:
            invalid = True
    if invalid:
        issue = "invalid_date_or_csv"
    elif first is None:
        issue = "no_date_evidence"
    elif outside:
        issue = "mixed_requested_month" if inside else "outside_requested_month"
    else:
        issue = None
    return KoenDateEvidence(issue, first.isoformat() if first else None, last.isoformat() if last else None)


def inspect_requested_month(path: Path, year: int, month: int) -> KoenDateEvidence:
    for encoding in ("utf-8-sig", "cp949"):
        try:
            return _scan(path, year, month, encoding)
        except UnicodeDecodeError:
            continue
        except csv.Error:
            return KoenDateEvidence("invalid_date_or_csv")
    return KoenDateEvidence("undecodable_csv")
