#!/usr/bin/env python3
"""WP-03 regression: doc scale numbers must come from registry/graph/catalog sources."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(PROJECT_ROOT / "scripts"))

import sync_docs_scale as scale  # noqa: E402  # pyright: ignore[reportMissingImports]


class TestDocsScale(unittest.TestCase):
    def test_authoritative_counts(self) -> None:
        truth = scale.collect_truth()
        self.assertEqual(truth["skills"], 259)
        self.assertEqual(truth["entrypoints"], 72)
        self.assertEqual(truth["node_rows"], 262)
        self.assertEqual(truth["quarantined"], 184)
        self.assertEqual(truth["catalog_workflow"], 8)

    def test_docs_currently_agree(self) -> None:
        self.assertEqual(scale.check_docs(scale.collect_truth()), [])

    def test_detects_tampered_number(self) -> None:
        truth = scale.collect_truth()
        with tempfile.TemporaryDirectory() as td:
            fake = Path(td) / "CLAUDE.md"
            fake.write_text("259 skills but 99 canonical `core.py`/`run.py` entrypoints\n")
            original = scale.DOCS
            old_root = scale.REPO_ROOT
            try:
                scale.DOCS = ("CLAUDE.md",)
                # monkeypatch REPO_ROOT so relative path resolves in tmp
                scale.REPO_ROOT = Path(td)
                errors = scale.check_docs(truth)
            finally:
                scale.DOCS = original
                scale.REPO_ROOT = old_root
            self.assertTrue(any("99" in e for e in errors), errors)


if __name__ == "__main__":
    unittest.main()
