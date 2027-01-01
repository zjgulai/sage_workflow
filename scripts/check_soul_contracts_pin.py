#!/usr/bin/env python3
"""Fail-closed verifier for the repo-root soul contracts pin mirror (WP-04).

Gate step contract:
- soul working tree absent  -> explicit SKIP with reason, exit 0 (CI has no soul checkout;
  skipping must be visible, not silent — and must not flip into fail-all)
- any pinned file missing / sha mismatch / new unlocked file under docs/contracts
  -> FAIL exit 1, naming the file (mirror 人工裁决后由 repin_soul_contracts.py 重打，本脚本不自行跟随)

Usage:
    python3 scripts/check_soul_contracts_pin.py [--pin contracts-pin.json] [--soul-root PATH]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
EXCLUDED = {"README.md", "contracts-pin.json", ".DS_Store"}


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check(pin_path: Path, soul_root_override: str | None = None) -> tuple[int, list[str]]:
    """Return (exit_code, messages)."""
    if not pin_path.is_file():
        return 1, [f"missing pin file: {pin_path}"]
    pin = json.loads(pin_path.read_text(encoding="utf-8"))
    raw_path = soul_root_override or pin.get("soul_repo_path", "")
    soul_root = Path(raw_path)
    if not soul_root_override and raw_path and not soul_root.is_absolute():
        soul_root = (pin_path.resolve().parent / soul_root).resolve()
    contracts_dir = soul_root / "docs" / "contracts"
    if not contracts_dir.is_dir():
        return 0, [f"SKIP: soul contracts dir not found at {contracts_dir} (本地无 soul checkout 时显式跳过)"]
    msgs: list[str] = []
    rc = 0
    pinned: dict[str, str] = {}
    for entry in pin.get("contracts", []):
        rel = entry["file"].removeprefix("docs/contracts/")
        pinned[rel] = entry["sha256"]
        f = contracts_dir / rel
        if not f.is_file():
            msgs.append(f"FAIL missing: {entry['file']}")
            rc = 1
            continue
        digest = sha256_file(f)
        if digest != entry["sha256"]:
            msgs.append(f"FAIL sha drift: {entry['file']} pinned={entry['sha256']} actual={digest}")
            rc = 1
    for f in sorted(contracts_dir.rglob("*")):
        if not f.is_file():
            continue
        rel = str(f.relative_to(contracts_dir))
        if Path(rel).name in EXCLUDED or rel == "contracts-pin.json":
            continue
        if rel not in pinned:
            msgs.append(f"FAIL unpinned file in soul: docs/contracts/{rel}")
            rc = 1
    if rc == 0:
        msgs.append(f"OK: {len(pinned)} pinned contracts match soul tree (soul_commit={pin.get('soul_commit')})")
    return rc, msgs


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pin", type=Path, default=REPO_ROOT / "contracts-pin.json")
    parser.add_argument("--soul-root", default=os.environ.get("SAGE_SOUL_ROOT") or None)
    args = parser.parse_args()
    rc, msgs = check(args.pin, args.soul_root)
    for m in msgs:
        print(m)
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
