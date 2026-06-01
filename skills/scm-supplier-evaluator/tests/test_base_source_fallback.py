#!/usr/bin/env python3
"""Regression tests for supplier data source fallback diagnostics."""

from __future__ import annotations

import contextlib
import importlib.util
import io
import types
import unittest
from pathlib import Path
from typing import Any


BASE_SOURCE_PATH = (
    Path(__file__).resolve().parents[1]
    / "references"
    / "data_sources"
    / "base_source.py"
)


def load_base_source_module() -> types.ModuleType:
    spec = importlib.util.spec_from_file_location("supplier_base_source", BASE_SOURCE_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


BASE_SOURCE = load_base_source_module()


class NullSource(BASE_SOURCE.BaseSupplierDataSource):
    def fetch_supplier_info(self, supplier_id: str, **kwargs: Any) -> None:
        return None


class FailingSource(BASE_SOURCE.BaseSupplierDataSource):
    def fetch_supplier_info(self, supplier_id: str, **kwargs: Any) -> None:
        raise RuntimeError("boom")


def make_config(name: str) -> Any:
    return BASE_SOURCE.DataSourceConfig(
        name=name,
        type=BASE_SOURCE.DataSourceType.LOCAL,
    )


class BaseSourceFallbackTests(unittest.TestCase):
    def test_fallback_exception_is_reported(self):
        primary = NullSource(make_config("primary"))
        fallback = FailingSource(make_config("fallback"))

        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            result = primary.fetch_with_fallback("supplier-1", fallback_sources=[fallback])

        self.assertIsNone(result)
        self.assertIn("Fallback source fallback failed: boom", output.getvalue())


if __name__ == "__main__":
    unittest.main()
