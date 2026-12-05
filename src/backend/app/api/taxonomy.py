from __future__ import annotations

import json
from pathlib import Path

from fastapi import APIRouter

router = APIRouter()

_DATA_PATH = Path(__file__).resolve().parent.parent / "data" / "org_taxonomy.json"
_ASSEMBLY_PATH = Path(__file__).resolve().parents[4] / "presets" / "assembly-index.json"

_EMPTY = {"meta": {"counts": {}}, "orgs": [], "scenarios": [], "experts": [],
          "task_scenarios": [], "tids": [], "lute_skills": [], "sanbao_assignments": {}}


@router.get("/taxonomy")
async def get_taxonomy() -> dict:
    if not _DATA_PATH.is_file():
        return _EMPTY
    data = json.loads(_DATA_PATH.read_text(encoding="utf-8"))
    if _ASSEMBLY_PATH.is_file():
        idx = json.loads(_ASSEMBLY_PATH.read_text(encoding="utf-8"))
        for expert in data.get("experts", []):
            expert["assembly"] = idx.get("experts", {}).get(expert.get("id"), {})
        data["assembly_workflows"] = idx.get("workflows", {})
    return data
