#!/usr/bin/env python3
"""WP-06 regression tests for capability_supply_map.csv and sync script."""

from __future__ import annotations

import csv
import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(PROJECT_ROOT / "layout" / "scripts"))

import sync_capability_supply_map as supply_map  # noqa: E402  # pyright: ignore[reportMissingImports]


class TestCapabilitySupplyMap(unittest.TestCase):
    def test_file_exists_and_has_270_rows(self) -> None:
        csv_path = PROJECT_ROOT / "layout" / "capability_supply_map.csv"
        self.assertTrue(csv_path.is_file(), "capability_supply_map.csv must exist")
        with csv_path.open(encoding="utf-8") as fh:
            reader = list(csv.DictReader(fh))
        self.assertEqual(len(reader), 270, "Must contain exactly 270 rows (259 skills + 8 wf + 3 adapters)")

    def test_exact_22_columns(self) -> None:
        csv_path = PROJECT_ROOT / "layout" / "capability_supply_map.csv"
        with csv_path.open(encoding="utf-8") as fh:
            reader = csv.DictReader(fh)
            self.assertEqual(reader.fieldnames, supply_map.COLUMNS)

    def test_closed_asset_kinds(self) -> None:
        csv_path = PROJECT_ROOT / "layout" / "capability_supply_map.csv"
        valid_kinds = {"workflow", "workbench", "skill", "knowledge_base", "extension_package", "tool_service"}
        with csv_path.open(encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                self.assertIn(row["asset_kind"], valid_kinds)

    def test_store_registry_state_is_not_registered(self) -> None:
        csv_path = PROJECT_ROOT / "layout" / "capability_supply_map.csv"
        with csv_path.open(encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                self.assertEqual(row["store_registry_state"], "not_registered", f"{row['slug']} must be not_registered")

    def test_seat_ids_match_pattern(self) -> None:
        csv_path = PROJECT_ROOT / "layout" / "capability_supply_map.csv"
        with csv_path.open(encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                seats = [s for s in row["seat_ids"].split(";") if s]
                for s in seats:
                    self.assertRegex(s, supply_map.SEAT_ID_RE)
                    self.assertNotIn("specialist-seat", s)

    def test_validation_catches_invalid_seat_id(self) -> None:
        fake_rows = [{"slug": "bad-skill", "asset_kind": "skill", "capability_id": "D01-01", "seat_ids": "specialist-seat-01", "store_registry_state": "not_registered"}]
        errs = supply_map.validate_rows(fake_rows)
        self.assertTrue(any("invalid seat_id" in e for e in errs), errs)


if __name__ == "__main__":
    unittest.main()
