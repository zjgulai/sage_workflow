#!/usr/bin/env python3
"""Republish the Soul repo's contracts pin as this repo's consumer mirror (WP-04).

Reads <soul_root>/docs/contracts/contracts-pin.json, re-verifies every file's
SHA-256 against the soul working tree, then writes a consumer-shaped pin at the
repo root. The soul repo stays the single source of truth (D-68); this file is
a pinned mirror, never a second definition.

Usage:
    python3 scripts/repin_soul_contracts.py --soul-root ../Sage-Native-soul [--out contracts-pin.json]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SUPPORTED_PIN_FORMATS: tuple[str, ...] = ("sage-contracts-pin-v1", "sage-contracts-pin-v1.1")


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _soul_commit(soul_root: Path) -> str:
    proc = subprocess.run(
        ["git", "-C", str(soul_root), "rev-parse", "HEAD"],
        capture_output=True,
        text=True,
    )
    return proc.stdout.strip() if proc.returncode == 0 else "unknown"


def repin(soul_root: Path, out_path: Path) -> list[str]:
    """Return list of drift errors; empty list means the pin was written."""
    soul_pin = soul_root / "docs" / "contracts" / "contracts-pin.json"
    if not soul_pin.is_file():
        return [f"soul pin not found: {soul_pin}"]
    data = json.loads(soul_pin.read_text(encoding="utf-8"))
    pin_format = data.get("pin_format")
    if pin_format not in SUPPORTED_PIN_FORMATS:
        return [f"unexpected pin_format: {pin_format!r}"]
    errors: list[str] = []
    for entry in data.get("contracts", []):
        f = soul_root / entry["file"]
        if not f.is_file():
            errors.append(f"missing: {entry['file']}")
            continue
        digest = sha256_file(f)
        if digest != entry["sha256"]:
            errors.append(f"sha drift: {entry['file']} pinned={entry['sha256']} actual={digest}")
    if errors:
        return errors
    rel_soul_path = Path(os.path.relpath(soul_root.resolve(), out_path.resolve().parent)).as_posix()
    mirror: dict[str, object] = {
        "pin_format": pin_format,
    }
    if "contract_epoch" in data:
        mirror["contract_epoch"] = data["contract_epoch"]
    if "compatibility_matrix_ref" in data:
        mirror["compatibility_matrix_ref"] = data["compatibility_matrix_ref"]
    mirror.update(
        {
            "consumer": "sage_workflow",
            "soul_repo": "Sage-Native-soul",
            "soul_repo_path": rel_soul_path,
            "soul_commit": _soul_commit(soul_root),
            "soul_pin_sha256": sha256_file(soul_pin),
            "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
            "contracts": data["contracts"],
        }
    )
    out_path.write_text(
        json.dumps(mirror, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return []


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--soul-root", required=True, type=Path)
    parser.add_argument("--out", type=Path, default=REPO_ROOT / "contracts-pin.json")
    args = parser.parse_args()
    errors = repin(args.soul_root, args.out)
    if errors:
        for e in errors:
            print(f"DRIFT {e}", file=sys.stderr)
        return 1
    print(f"pinned {len(json.loads(args.out.read_text())['contracts'])} contracts -> {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
