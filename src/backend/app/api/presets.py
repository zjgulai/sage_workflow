from __future__ import annotations

import json
from pathlib import Path

from fastapi import APIRouter

router = APIRouter()

_PRESETS_DIR = Path(__file__).resolve().parents[4] / "presets"

_EMPTY = {
    "workflows": {"workflows": []},
    "preset_skills": {"presets": []},
    "playbooks": [],
}


def _read_json(path: Path, default: dict) -> dict:
    if not path.is_file():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return default


@router.get("/presets")
async def get_presets() -> dict:
    """Assembly layer: Sanbao-format workflows + expert presets + playbooks."""
    workflows = _read_json(_PRESETS_DIR / "workflows.json", _EMPTY["workflows"])
    preset_skills = _read_json(_PRESETS_DIR / "preset-skills.json", _EMPTY["preset_skills"])

    playbooks = []
    pb_dir = _PRESETS_DIR / "playbooks"
    if pb_dir.is_dir():
        for f in sorted(pb_dir.glob("*.md")):
            playbooks.append({"id": f.stem, "title": f.stem, "content": f.read_text(encoding="utf-8")})

    return {
        "workflows": workflows.get("workflows", []),
        "presets": preset_skills.get("presets", []),
        "playbooks": playbooks,
        "generated_by": "scripts/build_presets.py",
    }
