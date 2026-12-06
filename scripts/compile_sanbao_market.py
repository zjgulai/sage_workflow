#!/usr/bin/env python3
"""Compile and verify `src/backend/app/data/market_catalog.json` for Sanbao Market.

Usage:
  python3 scripts/compile_sanbao_market.py           # write market_catalog.json
  python3 scripts/compile_sanbao_market.py --check   # fail if stale or invariant violated
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = REPO_ROOT / "src" / "backend"
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from skills._shared.market_compiler import build_market_catalog  # noqa: E402

OUT_PATH = BACKEND_DIR / "app" / "data" / "market_catalog.json"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--check",
        action="store_true",
        help="Verify invariants and check that market_catalog.json is up to date",
    )
    args = parser.parse_args()

    catalog, errors = build_market_catalog(REPO_ROOT)
    if errors:
        for err in errors[:30]:
            print(f"ERROR: {err}", file=sys.stderr)
        return 1

    rendered = json.dumps(catalog, ensure_ascii=False, indent=2) + "\n"
    if args.check:
        if not OUT_PATH.is_file():
            print(f"market_catalog_missing={OUT_PATH}", file=sys.stderr)
            return 1
        existing = OUT_PATH.read_text(encoding="utf-8")
        if existing != rendered:
            print(f"market_catalog_stale={OUT_PATH}", file=sys.stderr)
            return 1
        print(
            f"market_catalog_ok skills={catalog['total']} "
            f"categories={len(catalog['categories'])} sha256={catalog['catalog_sha256'][:12]}"
        )
        return 0

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(rendered, encoding="utf-8")
    print(
        f"wrote {OUT_PATH.relative_to(REPO_ROOT)} "
        f"skills={catalog['total']} categories={len(catalog['categories'])} "
        f"sha256={catalog['catalog_sha256'][:12]}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
