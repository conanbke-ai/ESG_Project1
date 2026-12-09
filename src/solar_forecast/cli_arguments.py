"""Shared parsing helpers for command-line arguments."""

from __future__ import annotations


def csv_list(value: str | None) -> list[str] | None:
    return [item.strip() for item in value.split(",") if item.strip()] if value else None
