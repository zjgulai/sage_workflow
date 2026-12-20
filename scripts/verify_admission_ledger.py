#!/usr/bin/env python3
"""WP-11: verify the local persistent admission ledger (data/lute_starlink.db).

Explicit SKIP when the local DB file is absent (CI checkout has no runtime DB).
Fails closed when present and any assertion fails:
- 7 ledger tables each have >= 1 row
- every skill_gate_runs row traces to its revision with matching bundle_sha256
- all six gate kinds recorded for at least one revision
- gate runs carry frozen_basis
- rule ledger: UNRESOLVED / reasonless DROPPED / constraint-weakening REWRITTEN fail
"""

from __future__ import annotations

import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = REPO_ROOT / "src" / "backend"
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

DB_PATH = REPO_ROOT / "data" / "lute_starlink.db"


def main() -> int:
    if not DB_PATH.is_file():
        print(f"SKIP: local ledger DB not found at {DB_PATH} (CI checkout has no runtime DB)")
        return 0

    from sqlalchemy import create_engine
    from sqlalchemy.orm import sessionmaker

    from app.services.admission_ledger import verify_admission_ledger

    engine = create_engine(f"sqlite:///{DB_PATH}")
    Session = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    db = Session()
    try:
        errors = verify_admission_ledger(db)
    finally:
        db.close()
    if errors:
        for err in errors[:30]:
            print(f"LEDGER ERROR: {err}", file=sys.stderr)
        return 1
    print("OK: admission ledger verified (7 tables non-empty, gate sha traceable, rule ledger valid)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
