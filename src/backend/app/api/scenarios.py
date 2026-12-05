from __future__ import annotations

import json
from pathlib import Path

from fastapi import APIRouter

router = APIRouter()

_DATA_PATH = Path(__file__).resolve().parent.parent / "data" / "xpert_scenarios.json"


@router.get("/scenarios")
async def get_scenarios() -> dict:
    if not _DATA_PATH.is_file():
        return {"source": "", "total": 0, "tree": {}}
    return json.loads(_DATA_PATH.read_text(encoding="utf-8"))
