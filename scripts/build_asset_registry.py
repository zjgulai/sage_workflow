#!/usr/bin/env python3
"""Build assets/registry.yaml — 全生态 skill 资产注册表（ADR-0003 M0）。

扫描本仓 skills/ under_review_skill/ archive/ xpert-skills/，
导入外部清单（Sanbao manifest 六份、paper2skills skill-index、
Career skill_inventory），并登记 bulk source collections。

外部源全部只读；重跑幂等。Sanbao 条目若 assets/sanbao-alignment.json
已存在则回填对齐状态。

用法:
  python3 scripts/build_asset_registry.py [--no-external]
      [--sanbao-manifest-dir PATH] [--paper2skills-dir PATH]
      [--career-dir PATH] [--skill-lib-dir PATH] [--voa-dir PATH]
      [--sage-pilot-dir PATH] [--xpert-dir PATH]
"""
import argparse
import json
import os
import re
from datetime import datetime, timezone
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_PATH = REPO_ROOT / "assets/registry.yaml"
ALIGNMENT_PATH = REPO_ROOT / "assets/sanbao-alignment.json"

DEFAULTS = {
    "sanbao_manifest": REPO_ROOT / "sources" / "sanbao" / "dsh-overseas-skills" / "manifest",
    "paper2skills": REPO_ROOT / "sources" / "paper2skills",
    "career": REPO_ROOT / "sources" / "asset-alignment" / "career-skill-library",
    "skill_lib": REPO_ROOT / "sources" / "asset-alignment" / "shill-library",
    "voa": REPO_ROOT / "sources" / "asset-alignment" / "voa-accio",
    "sage_pilot": REPO_ROOT / "sources" / "asset-alignment" / "sage-pilot",
    "xpert": REPO_ROOT / "xpert",
}

SANBAO_MANIFESTS = [
    "skills.json", "81-skills.json", "fullstack-skills.json",
    "marketing-skills.json", "generic-skills.json", "extra-skills.json",
]

LUTE_DIRS = [
    ("skills", "production"),
    ("under_review_skill", "under_review"),
    ("archive", "archive"),
]


def parse_frontmatter(path: Path) -> dict:
    try:
        text = path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
    m = re.match(r"^---\s*\n(.*?)\n---", text, re.S)
    if not m:
        return {}
    try:
        return yaml.safe_load(m.group(1)) or {}
    except yaml.YAMLError:
        return {}


def scan_skill_dirs(root: Path, state: str, source: str, kind: str = "skill"):
    """Yield asset entries for skill packages under root.

    A package = dir containing SKILL.md with no ancestor (below root)
    that also contains SKILL.md — this excludes templates/fixtures
    nested inside another skill's assets/ (e.g. lute-skills-creator
    assets/templates/minimal-skill).
    """
    entries = []
    if not root.is_dir():
        return entries
    all_md = sorted(root.rglob("SKILL.md"))
    pkg_dirs = {p.parent for p in all_md}
    for skill_md in all_md:
        pkg = skill_md.parent
        nested = False
        for anc in pkg.parents:
            if anc == root.parent or not str(anc).startswith(str(root)):
                break
            if anc in pkg_dirs:
                nested = True
                break
        if nested:
            continue
        rel = pkg.relative_to(REPO_ROOT) if pkg.is_relative_to(REPO_ROOT) else pkg
        fm = parse_frontmatter(skill_md)
        entries.append({
            "id": f"{kind}/{fm.get('name') or pkg.name}",
            "kind": kind,
            "name": fm.get("name") or pkg.name,
            "title": fm.get("title") or pkg.name,
            "description": (fm.get("description") or "").strip()[:500] if isinstance(fm.get("description"), str) else "",
            "version": str(fm.get("version") or ""),
            "state": state,
            "source": source,
            "path": str(rel),
        })
    return entries


def load_sanbao_names(manifest_dir: Path):
    """Union of skill entries across Sanbao manifest files, dedup by name."""
    names = {}
    order = []
    for fname in SANBAO_MANIFESTS:
        fpath = manifest_dir / fname
        if not fpath.is_file():
            continue
        try:
            data = json.loads(fpath.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        skills = data.get("skills") if isinstance(data, dict) else None
        if not isinstance(skills, list):
            continue
        batch = fname.replace(".json", "").replace("-skills", "")
        for s in skills:
            if not isinstance(s, dict) or not s.get("name"):
                continue
            name = s["name"]
            cats = s.get("categoryTitle") or s.get("category") or ""
            if name not in names:
                names[name] = {
                    "sanbao_name": name,
                    "title": s.get("title") or name,
                    "category": s.get("category") or "",
                    "categoryTitle": s.get("categoryTitle") or "",
                    "toolBacked": bool(s.get("toolBacked")),
                    "importable": s.get("importable"),
                    "summaryZh": (s.get("summaryZh") or s.get("userSummary") or "")[:300],
                    "manifest_batches": [batch],
                    "generic_src": s.get("src"),
                }
                order.append(name)
            else:
                if batch not in names[name]["manifest_batches"]:
                    names[name]["manifest_batches"].append(batch)
                if cats and not names[name]["category"]:
                    names[name]["category"] = s.get("category") or ""
                    names[name]["categoryTitle"] = s.get("categoryTitle") or ""
    return [names[n] for n in order]


def scan_xpert(xpert_skills_dir: Path):
    entries = []
    if not xpert_skills_dir.is_dir():
        return entries
    for tid_dir in sorted(xpert_skills_dir.iterdir()):
        if not tid_dir.is_dir():
            continue
        meta = {}
        meta_path = tid_dir / "references" / "meta.json"
        if meta_path.is_file():
            try:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                pass
        tid = meta.get("tid") or tid_dir.name
        entries.append({
            "id": f"evidence-pack/xpert-{tid}",
            "kind": "evidence-pack",
            "name": f"xpert-{tid}",
            "title": meta.get("三级skill") or meta.get("二级skill") or tid,
            "description": (meta.get("skill描述") or "")[:500],
            "version": "1.0.0",
            "state": "registered",
            "spec_compliance": "evidence-pack-v1",
            "promotion_batch": "xpert-wave-01",
            "source": "xpert-answers",
            "path": f"xpert-skills/{tid_dir.name}",
            "tid": tid,
            "s2": meta.get("s2") or meta.get("二级skill"),
            "s3": meta.get("s3") or meta.get("三级skill"),
            "experts": meta.get("experts") or [],
            "corresponding_roles": meta.get("对应岗位") or "",
        })
    return entries


def load_method_cards(paper2skills_dir: Path):
    idx = paper2skills_dir / "playbook" / "assets" / "skill-index.json"
    entries = []
    if not idx.is_file():
        return entries
    try:
        data = json.loads(idx.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return entries
    for item in data if isinstance(data, list) else []:
        if not isinstance(item, dict) or not item.get("id"):
            continue
        entries.append({
            "id": f"method-card/{item['id']}",
            "kind": "method-card",
            "name": item["id"],
            "title": item.get("title") or item["id"],
            "description": (item.get("summary") or "")[:500],
            "state": "registered",
            "source": "paper2skills-vault",
            "domain": item.get("domain") or "",
            "path": f"sources/paper2skills/paper2skills-vault/{item.get('domain', '')}/{item['id']}.md",
        })
    return entries


def count_dirs(path: Path) -> int:
    try:
        return sum(1 for p in path.iterdir() if p.is_dir())
    except OSError:
        return 0


def count_skill_packages(path: Path) -> int:
    """Count SKILL.md package roots (same ancestor rule as scan_skill_dirs)."""
    if not path.is_dir():
        return 0
    all_md = list(path.rglob("SKILL.md"))
    pkg_dirs = {p.parent for p in all_md}
    n = 0
    for md in all_md:
        pkg = md.parent
        if any(anc in pkg_dirs for anc in pkg.parents if str(anc).startswith(str(path))):
            continue
        n += 1
    return n


def count_files(path: Path, suffix: str) -> int:
    try:
        return sum(1 for p in path.iterdir() if p.is_file() and p.name.endswith(suffix))
    except OSError:
        return 0


def display_path(path: Path) -> str:
    try:
        return path.resolve().relative_to(REPO_ROOT.resolve()).as_posix()
    except (OSError, ValueError):
        return str(path)


def build_collections(args, sanbao_name_count: int = 0) -> list:
    cols = []

    def add(cid, kind, path, count, fmt, note=""):
        cols.append({
            "id": cid, "kind": "source-collection", "asset_kind": kind,
            "path": display_path(Path(path)), "count": count, "format": fmt, "note": note,
        })

    career = Path(args.career)
    inv = career / "skill_inventory.json"
    inv_count = None
    if inv.is_file():
        try:
            inv_count = len(json.loads(inv.read_text(encoding="utf-8")))
        except (OSError, json.JSONDecodeError):
            pass
    add("career-skill-library", "skill-library", career / "skills",
        count_dirs(career / "skills") or inv_count or 0, "skill-package",
        "NNNNN-<name> 前缀目录；本仓仅纳入 sanbao-alignment 实际引用的候选快照")

    skill_lib = Path(args.skill_lib)
    add("shill-library-genspark", "skill-library", skill_lib / "skills-genspark",
        count_dirs(skill_lib / "skills-genspark"), "skill-package",
        "skill管理 writeback 候选快照；本仓仅纳入 sanbao-alignment 实际引用对象")
    add("shill-library-qoder", "skill-library", skill_lib / "skills-Qoder",
        count_files(skill_lib / "skills-Qoder", ".md"), "lightweight-card",
        "Qoder 平台技能目录引用快照，单文件卡非完整包")

    voa = Path(args.voa)
    add("voa-accio-skills", "skill-library", voa, count_skill_packages(voa), "skill-package",
        "Accio 批次导入候选快照")

    pilot = Path(args.sage_pilot)
    add("sage-pilot-skills", "skill-library", pilot, count_skill_packages(pilot), "skill-package",
        "Sage assets/experts pilot 引用快照")

    sanbao = Path(args.sanbao_manifest)
    add("sanbao-manifest", "catalog-metadata", sanbao, sanbao_name_count, "manifest-json",
        "六份 manifest 合计 ~377 名；仓内无正文，仅 body_excerpt 证据快照")

    p2s = Path(args.paper2skills)
    vault = p2s / "paper2skills-vault"
    add("paper2skills-vault", "method-card-library", vault,
        sum(1 for _ in vault.rglob("*.md")) if vault.is_dir() else 0,
        "method-card", "论文蒸馏知识卡引用子集；不纳入完整 paper_to_skills 项目")

    xpert = Path(args.xpert)
    n_answers = 0
    ans = xpert / "answers"
    if ans.is_dir():
        try:
            n_answers = sum(1 for p in ans.iterdir() if p.is_dir() and p.name != "_shared")
        except OSError:
            pass
    add("xpert-answers", "evidence-pack-source", ans, n_answers, "answer-pack",
        "TASK+answer.json+attachments+deliverables+rubric；xpert-skills/ 由此生成")

    return cols


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--no-external", action="store_true", help="只扫描本仓目录")
    ap.add_argument("--refresh-local", action="store_true",
                    help="保留已有外部条目与 collections，刷新本仓四目录与 Sanbao 对齐状态")
    for key, default in DEFAULTS.items():
        ap.add_argument(f"--{key.replace('_', '-')}-dir", dest=key, default=str(default))
    args = ap.parse_args()

    if args.refresh_local and OUT_PATH.is_file():
        prev = yaml.safe_load(OUT_PATH.read_text(encoding="utf-8")) or {}
        ext_assets = [
            a for a in (prev.get("assets") or [])
            if a.get("source") in ("paper2skills-vault", "sanbao-catalog")
        ]
        local_assets = []
        for d, state in LUTE_DIRS:
            local_assets.extend(scan_skill_dirs(REPO_ROOT / d, state, "lute-native"))
        local_assets.extend(scan_xpert(REPO_ROOT / "xpert-skills"))
        assets = local_assets + ext_assets
        if ALIGNMENT_PATH.is_file():
            align = json.loads(ALIGNMENT_PATH.read_text(encoding="utf-8")).get("entries", {})
            for a in assets:
                if a.get("source") == "sanbao-catalog" and a["name"] in align:
                    e = align[a["name"]]
                    a["alignment_status"] = e.get("status")
                    a["canonical_path"] = (e.get("canonical") or {}).get("path")
                    if e.get("status") == "already-in-lute":
                        a["state"] = "materialized-in-lute"
        prev["assets"] = assets
        prev.setdefault("meta", {})["generated_at"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
        with OUT_PATH.open("w", encoding="utf-8") as f:
            yaml.safe_dump(prev, f, allow_unicode=True, sort_keys=False, width=120)
        by_kind = {}
        by_state = {}
        for a in assets:
            by_kind[a["kind"]] = by_kind.get(a["kind"], 0) + 1
            by_state[a["state"]] = by_state.get(a["state"], 0) + 1
        print(f"refreshed {OUT_PATH} assets={len(assets)} kind={by_kind} state={by_state}")
        return

    assets = []
    for d, state in LUTE_DIRS:
        assets.extend(scan_skill_dirs(REPO_ROOT / d, state, "lute-native"))
    assets.extend(scan_xpert(REPO_ROOT / "xpert-skills"))

    if not args.no_external:
        assets.extend(load_method_cards(Path(args.paper2skills)))
        for s in load_sanbao_names(Path(args.sanbao_manifest)):
            entry = {
                "id": f"skill/{s['sanbao_name']}",
                "kind": "skill",
                "name": s["sanbao_name"],
                "title": s["title"],
                "description": s["summaryZh"],
                "version": "",
                "state": "pending-materialization",
                "source": "sanbao-catalog",
                "sanbao_category": s["category"],
                "sanbao_categoryTitle": s["categoryTitle"],
                "toolBacked": s["toolBacked"],
                "manifest_batches": s["manifest_batches"],
                "path": None,
                "alignment_ref": "assets/sanbao-alignment.json",
            }
            if s.get("generic_src"):
                entry["generic_src"] = s["generic_src"]
            assets.append(entry)

    # 回填 Sanbao 对齐状态
    if ALIGNMENT_PATH.is_file():
        try:
            align = json.loads(ALIGNMENT_PATH.read_text(encoding="utf-8"))
            entries = align.get("entries", {})
            for a in assets:
                if a.get("source") == "sanbao-catalog" and a["name"] in entries:
                    e = entries[a["name"]]
                    a["alignment_status"] = e.get("status")
                    a["canonical_path"] = (e.get("canonical") or {}).get("path")
        except (OSError, json.JSONDecodeError):
            pass

    registry = {
        "meta": {
            "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "generator": "scripts/build_asset_registry.py",
            "adr": "docs/adr/ADR-0003-skill-lifecycle-full-program.md",
            "note": "assets/ 为生成物；外部源路径仅溯源指针，不进生产镜像",
        },
        "collections": build_collections(args, len(load_sanbao_names(Path(args.sanbao_manifest))) if not args.no_external else 0),
        "assets": assets,
    }

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    with OUT_PATH.open("w", encoding="utf-8") as f:
        yaml.safe_dump(registry, f, allow_unicode=True, sort_keys=False, width=120)

    by_kind = {}
    by_state = {}
    for a in assets:
        by_kind[a["kind"]] = by_kind.get(a["kind"], 0) + 1
        by_state[a["state"]] = by_state.get(a["state"], 0) + 1
    print(f"wrote {OUT_PATH}  assets={len(assets)}")
    print(f"  kind:  {by_kind}")
    print(f"  state: {by_state}")
    print(f"  collections: {len(registry['collections'])}")


if __name__ == "__main__":
    main()
