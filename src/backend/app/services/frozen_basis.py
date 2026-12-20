"""Frozen test-basis triple for gate artifacts (WP-11 / D-76).

Every refinery gate run records the frozen basis it was measured against:
- sage_commit  : Sanbao (Sage.app) code baseline commit (soul D-76 freeze)
- store_commit : Sage-2.0 (Sage Store 供给站) code baseline commit
- wf_catalog_sha256 : this repo's compiled market_catalog.json catalog_sha256
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from app.core.config import get_settings

SAGE_COMMIT = "d8b04e2"
STORE_COMMIT = "abc5ce6"


def frozen_basis(repo_root: Path | None = None) -> dict[str, str]:
    root = repo_root or get_settings().repository_root
    catalog_path = Path(root) / "src" / "backend" / "app" / "data" / "market_catalog.json"
    catalog_sha = ""
    if catalog_path.is_file():
        try:
            data: Any = json.loads(catalog_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                catalog_sha = str(data.get("catalog_sha256") or "")
        except (OSError, json.JSONDecodeError):
            catalog_sha = ""
    return {
        "sage_commit": SAGE_COMMIT,
        "store_commit": STORE_COMMIT,
        "wf_catalog_sha256": catalog_sha,
    }
