"""Import-compatible wrapper for the hyphenated validate-data.py CLI module."""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

_impl_path = Path(__file__).with_name("validate-data.py")
_spec = importlib.util.spec_from_file_location("_sorftime_validate_data_impl", _impl_path)
if _spec is None or _spec.loader is None:  # pragma: no cover - defensive import guard
    raise ImportError(f"cannot load {_impl_path}")
_module = importlib.util.module_from_spec(_spec)
sys.modules[_spec.name] = _module
_spec.loader.exec_module(_module)

validate_csv = _module.validate_csv
