from __future__ import annotations

import json
from pathlib import Path

from fastapi import APIRouter

router = APIRouter()

_DATA_PATH = Path(__file__).resolve().parent.parent / "data" / "org_taxonomy.json"


@router.get("/taxonomy")
async def get_taxonomy() -> dict:
    if not _DATA_PATH.is_file():
        return {"meta": {"counts": {}}, "orgs": [], "scenarios": [], "experts": [],
                "task_scenarios": [], "tids": [], "lute_skills": [], "sanbao_assignments": {}}
    return json.loads(_DATA_PATH.read_text(encoding="utf-8"))
