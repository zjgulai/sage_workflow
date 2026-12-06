from __future__ import annotations

import json
import os
from datetime import datetime
from pathlib import Path

import yaml
from fastapi import APIRouter, Depends

from app.core.config import Settings, get_settings

router = APIRouter()

STAGES = {
    "under_review_skill": "incubation",
    "skills": "production",
}
ARCHIVE_SKIP_DIRS = {"docs", "scripts", "snapshots", "__pycache__", ".git"}
RESOURCE_DIRS = ["references", "tests", "scripts", "examples"]


def _parse_frontmatter(skill_md: Path) -> dict:
    try:
        text = skill_md.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
    if not text.startswith("---"):
        return {}
    end = text.find("\n---", 3)
    if end == -1:
        return {}
    try:
        data = yaml.safe_load(text[3:end])
        return data if isinstance(data, dict) else {}
    except yaml.YAMLError:
        return {}


def _skill_item(directory: Path, stage: str, repo_root: Path) -> dict:
    skill_md = directory / "SKILL.md"
    fm = _parse_frontmatter(skill_md) if skill_md.is_file() else {}
    rel = directory.relative_to(repo_root).as_posix()
    return {
        "name": str(fm.get("name") or directory.name),
        "stage": stage,
        "path": rel,
        "description": str(fm.get("description") or "").strip(),
        "complexity": str(fm.get("complexity") or ""),
        "version": str(fm.get("version") or ""),
        "missing_skill_md": not skill_md.is_file(),
        "has_readme": (directory / "README.md").is_file(),
        "has_manifest": (directory / ".skill-meta" / "manifest.yaml").is_file(),
        "resources": [d for d in RESOURCE_DIRS if (directory / d).is_dir()],
    }


def _scan_stage(repo_root: Path, dirname: str, stage: str) -> list[dict]:
    base = repo_root / dirname
    if not base.is_dir():
        return []
    items = []
    for entry in sorted(base.iterdir()):
        if entry.is_dir() and not entry.name.startswith((".", "_")):
            if not any(p.is_file() for p in entry.rglob("*")):
                continue
            items.append(_skill_item(entry, stage, repo_root))
    return items


def _scan_archive(repo_root: Path) -> list[dict]:
    base = repo_root / "archive"
    items = []
    if not base.is_dir():
        return items
    for dirpath, dirnames, _filenames in os.walk(base):
        dirnames[:] = [d for d in dirnames if d not in ARCHIVE_SKIP_DIRS and not d.startswith(".")]
        current = Path(dirpath)
        if (current / "SKILL.md").is_file():
            items.append(_skill_item(current, "archive", repo_root))
            dirnames[:] = []
    return sorted(items, key=lambda i: i["name"])


@router.get("/lifecycle")
async def get_lifecycle(settings: Settings = Depends(get_settings)) -> dict:
    root = settings.repository_root
    items = (
        _scan_stage(root, "under_review_skill", "incubation")
        + _scan_stage(root, "skills", "production")
        + _scan_archive(root)
    )
    counts = {"incubation": 0, "production": 0, "archive": 0}
    for item in items:
        counts[item["stage"]] += 1
    return {"items": items, "counts": counts}


def _latest_routing_run(repo_root: Path) -> dict | None:
    runs_dir = repo_root / "eval" / "runs"
    if not runs_dir.is_dir():
        return None
    candidates = []
    for p in runs_dir.glob("*.json"):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        lex = data.get("lexical")
        if isinstance(lex, dict) and lex.get("n_cases"):
            candidates.append((p.stat().st_mtime, p.name, data))
    if not candidates:
        return None
    _, name, data = max(candidates, key=lambda t: t[0])
    lex = data["lexical"]
    misses = [
        {
            "query": c.get("query", ""),
            "expected": c.get("expected", ""),
            "rank": c.get("rank"),
            "top3": c.get("top3", []),
            "avoid_leak": c.get("avoid_leak", False),
        }
        for c in lex.get("cases", [])
        if not c.get("hit1")
    ]
    per_skill: dict[str, dict] = {}
    for c in lex.get("cases", []):
        exp = c.get("expected", "")
        slot = per_skill.setdefault(exp, {"total": 0, "hit1": 0})
        slot["total"] += 1
        slot["hit1"] += int(bool(c.get("hit1")))
    skill_scores = {
        name: {"hit1": s["hit1"], "total": s["total"], "rate": round(s["hit1"] / s["total"], 3)}
        for name, s in sorted(per_skill.items())
        if s["total"]
    }
    return {
        "available": True,
        "run_file": name,
        "ts": data.get("ts", ""),
        "n_cases": lex.get("n_cases", 0),
        "skills_in_catalog": data.get("skills_in_catalog", 0),
        "hit_at_1": lex.get("hit@1"),
        "hit_at_3": lex.get("hit@3"),
        "hit_at_5": lex.get("hit@5"),
        "mrr": lex.get("mrr"),
        "avoid_leak_rate": lex.get("avoid_leak_rate"),
        "diff": data.get("diff"),
        "diff_vs": data.get("diff_vs"),
        "misses": misses[:100],
        "n_misses": len(misses),
        "skill_scores": skill_scores,
    }


@router.get("/lifecycle/routing")
async def get_lifecycle_routing(settings: Settings = Depends(get_settings)) -> dict:
    run = _latest_routing_run(settings.repository_root)
    if run is None:
        return {"available": False, "reason": "no routing bench run found — run scripts/route_bench.py"}
    return run
