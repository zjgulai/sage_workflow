"""Shared file hashing and YAML loading helpers for layout governance scripts."""
from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any, Type

import yaml


class GovernanceIOError(ValueError):
    """Base error raised when a governance YAML file cannot be loaded."""


def sha256_file(path: Path) -> str:
    """Compute SHA-256 hex digest of a file in 64 KiB chunks."""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_yaml_dict(
    path: Path,
    error_cls: Type[Exception] = GovernanceIOError,
    top_level_message: str = "top level must be an object",
) -> dict[str, Any]:
    """Load a YAML file and ensure its root is a mapping, raising error_cls on failure."""
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as exc:
        raise error_cls(f"{path}: invalid YAML: {exc}") from exc
    if not isinstance(value, dict):
        raise error_cls(f"{path}: {top_level_message}")
    return value
