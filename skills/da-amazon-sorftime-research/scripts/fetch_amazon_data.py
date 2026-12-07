"""Import-compatible wrapper for the hyphenated fetch-amazon-data.py CLI module."""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

_impl_path = Path(__file__).with_name("fetch-amazon-data.py")
_spec = importlib.util.spec_from_file_location("_sorftime_fetch_amazon_data_impl", _impl_path)
if _spec is None or _spec.loader is None:  # pragma: no cover - defensive import guard
    raise ImportError(f"cannot load {_impl_path}")
_module = importlib.util.module_from_spec(_spec)
sys.modules[_spec.name] = _module
_spec.loader.exec_module(_module)

main = _module.main
validate_data = _module.validate_data
DataFetchError = _module.DataFetchError
