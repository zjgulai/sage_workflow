from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import StreamingResponse

router = APIRouter()

_PACKAGES_ROOT = Path(__file__).resolve().parents[4] / "xpert-skills"
_INDEX_PATH = _PACKAGES_ROOT / "index.json"


def _load_index() -> dict:
    if not _INDEX_PATH.is_file():
        return {"count": 0, "items": []}
    return json.loads(_INDEX_PATH.read_text(encoding="utf-8"))


def _pkg_dir(tid: str) -> Path:
    if not tid.isdigit() or not (10 <= len(tid) <= 25):
        raise HTTPException(status_code=400, detail="invalid tid")
    d = _PACKAGES_ROOT / tid
    if not (d / "SKILL.md").is_file():
        raise HTTPException(status_code=404, detail="skill package not found")
    return d


def _read(pkg: Path, rel: str, limit: int = 400_000) -> str:
    p = pkg / rel
    if not p.is_file():
        return ""
    return p.read_text(encoding="utf-8", errors="replace")[:limit]


def _asset_list(pkg: Path) -> list[dict]:
    out = []
    for group in ("inputs", "deliverables"):
        base = pkg / "assets" / group
        if base.is_dir():
            for f in sorted(base.iterdir()):
                if f.is_file():
                    out.append({"group": group, "name": f.name, "size": f.stat().st_size})
    return out


@router.get("/xpert-skills")
def list_xpert_skills(q: str = Query(default="")):
    idx = _load_index()
    items = idx.get("items", [])
    if q:
        ql = q.lower()
        items = [i for i in items
                 if ql in (i.get("s3", "") + i.get("s2", "") + i.get("post", "")
                           + i.get("skill_desc", "")).lower()]
    return {"count": len(items), "total": idx.get("count", 0), "items": items}


@router.get("/xpert-skills/{tid}")
def get_xpert_skill(tid: str):
    pkg = _pkg_dir(tid)
    meta = {}
    meta_raw = _read(pkg, "references/meta.json")
    if meta_raw:
        try:
            meta = json.loads(meta_raw)
        except json.JSONDecodeError:
            meta = {}
    return {
        "tid": tid,
        "name": f"xpert-{tid}",
        "skill_md": _read(pkg, "SKILL.md"),
        "meta": meta,
        "prompt": _read(pkg, "examples/prompt.txt"),
        "task": _read(pkg, "references/task.md"),
        "rubric": _read(pkg, "references/rubric.md"),
        "golden": _read(pkg, "references/golden.md"),
        "doubao": _read(pkg, "references/doubao.md"),
        "assets": _asset_list(pkg),
    }


@router.get("/xpert-skills/{tid}/bundle.zip")
def get_xpert_skill_bundle(tid: str):
    pkg = _pkg_dir(tid)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(pkg.rglob("*")):
            if f.is_file():
                zf.write(f, f.relative_to(pkg).as_posix())
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="xpert-{tid}.zip"'},
    )
