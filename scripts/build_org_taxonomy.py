#!/usr/bin/env python3
"""Build src/backend/app/data/org_taxonomy.json — 五级分类目录快照。

数据源（全部只读）：
  GitHub zjgulai/Sanbao assets/experts/ : expert-registry / role-assignments / role-records / skill-map
  GitHub zjgulai/AI-Native-Organization : docs/04-organization/organization-graph.json（4 平面 + domain_views）
  本地 xpert 仓                          : batches/wave_plan.json + answers/<tid>/answer.json（766 tid）
  本地 lute 仓                           : layout/skills_structure.csv（81 skill）
  本地 Sanbao repository-snapshot        : dsh-overseas-skills/docs/skill-taxonomy-v2.md（场景标题）
                                          + scripts/81-mapping.json（lute↔Sanbao 名桥接，第二步用）

用法：
  python3 scripts/build_org_taxonomy.py [--xpert-dir PATH] [--sanbao-snapshot PATH]
                                        [--no-gh]   # 纯本地模式：跳过 GitHub 抓取，读 --cache-dir

GitHub 文件经 `gh api` 拉取（需 gh 已认证对应 private 仓）；拉取结果缓存在
.tmp/taxonomy_sources/（gitignored），--no-gh 时直接复用缓存。
"""

import argparse
import base64
import csv
import json
import re
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
from skills._shared.market_compiler import LUTE_TO_SANBAO_BRIDGE, ALL_LUTE_PREFIXES  # noqa: E402

OUT_PATH = REPO_ROOT / "src/backend/app/data/org_taxonomy.json"
CACHE_DIR = REPO_ROOT / ".tmp/taxonomy_sources"

SANBAO_REPO = "zjgulai/Sanbao"
ORG_REPO = "zjgulai/AI-Native-Organization"
SANBAO_EXPERTS_PREFIX = "assets/experts"
ORG_GRAPH_PATH = "docs/04-organization/organization-graph.json"

SANBAO_FILES = [
    "expert-registry.json",
    "role-assignments.json",
    "role-records.json",
    "skill-map.json",
]

# taxonomy-v2.md 中大场景字母 → role-assignments 使用的 scenario key
SCENARIO_KEY_MAP = {
    "A": "a-market", "B": "b-product", "C": "c-content-brand", "D": "d-traffic",
    "E": "e-sales", "F": "f-fulfillment", "G": "g-insight", "H": "h-enable",
}


def gh_fetch(repo: str, path: str) -> bytes:
    """Fetch a file's raw content from a private GitHub repo via gh api."""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache = CACHE_DIR / f"{repo.replace('/', '_')}__{path.replace('/', '__')}"
    if cache.exists():
        return cache.read_bytes()
    proc = subprocess.run(
        ["gh", "api", "-H", "Accept: application/vnd.github.raw",
         f"repos/{repo}/contents/{path}"],
        capture_output=True,
    )
    if proc.returncode != 0:
        sys.exit(f"gh api failed for {repo}/{path}: {proc.stderr.decode()[:300]}")
    cache.write_bytes(proc.stdout)
    return proc.stdout


def load_json_source(repo: str, path: str, no_gh: bool) -> dict:
    if no_gh:
        cache = CACHE_DIR / f"{repo.replace('/', '_')}__{path.replace('/', '__')}"
        if not cache.exists():
            sys.exit(f"cache miss (use without --no-gh first): {cache}")
        return json.loads(cache.read_text())
    return json.loads(gh_fetch(repo, path))


def parse_taxonomy_v2(md_path: Path) -> dict:
    """Parse skill-taxonomy-v2.md → {scenarios:[{key,title,subs:[{key,title}]}]}"""
    text = md_path.read_text(encoding="utf-8")
    scenarios = []
    cur = None
    for line in text.splitlines():
        m = re.match(r"^### ([A-H]) (.+?)（\d+ 个技能）", line.strip())
        if m:
            letter, title = m.group(1), m.group(2).strip()
            cur = {"key": SCENARIO_KEY_MAP[letter], "letter": letter,
                   "title": title, "subs": []}
            scenarios.append(cur)
            continue
        m = re.match(r"^\*\*([a-z]\d-[a-z0-9-]+) · (.+?)（\d+）\*\*", line.strip())
        if m and cur is not None:
            cur["subs"].append({"key": m.group(1), "title": m.group(2).strip()})
    return {"scenarios": scenarios}


def parse_answer_fields(answer_path: Path) -> dict:
    """Extract display fields from one xpert answer.json (list of field rows)."""
    try:
        rows = json.loads(answer_path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    fields = {}
    for row in rows:
        if isinstance(row, dict) and row.get("字段") not in fields:
            fields[row["字段"]] = row.get("内容")
    return fields


def clip(s, n=160):
    s = str(s or "").strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def _build_lute_skills_list(sanbao_assignments: dict, alias_map: dict, skill_experts_map: dict) -> list[dict]:
    sanbao_names = set(sanbao_assignments)

    def bridge(name: str):
        if name in sanbao_names:
            return name
        if name in LUTE_TO_SANBAO_BRIDGE and LUTE_TO_SANBAO_BRIDGE[name] in sanbao_names:
            return LUTE_TO_SANBAO_BRIDGE[name]
        if name in alias_map and alias_map[name] in sanbao_names:
            return alias_map[name]
        for p in ALL_LUTE_PREFIXES:
            if name.startswith(p) and name[len(p):] in sanbao_names:
                return name[len(p):]
        return None

    lute_skills = []
    with open(REPO_ROOT / "layout/skills_structure.csv", newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            canon = bridge(row["name"])
            hit = sanbao_assignments.get(canon) if canon else None
            bridged = hit.get("roles", []) if hit else []
            extra = [e for e in skill_experts_map.get(row["name"], []) if e not in bridged]
            lute_skills.append({
                "name": row["name"],
                "business_domain": row.get("business_domain", ""),
                "tech_type": row.get("tech_type", ""),
                "complexity": row.get("complexity", ""),
                "description": clip(row.get("description"), 200),
                "sanbao_name": canon,
                "scenario": hit.get("scenario") if hit else None,
                "sub": hit.get("sub") if hit else None,
                "experts": bridged + extra,
            })
    return lute_skills


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--xpert-dir", default=str(Path.home() / "project/xpert"))
    ap.add_argument("--sanbao-snapshot",
                    default=str(Path.home() / "project/Sage_hub/Sanbao/repository-snapshot/packages/capabilities/dsh-overseas-skills"))
    ap.add_argument("--no-gh", action="store_true", help="use cached GitHub files only")
    ap.add_argument("--in-repo-refresh", action="store_true",
                    help="refresh lute_skills bridge in existing org_taxonomy.json using only in-repo files")
    args = ap.parse_args()

    if args.in_repo_refresh and OUT_PATH.is_file():
        existing = json.loads(OUT_PATH.read_text(encoding="utf-8"))
        mappings_path = REPO_ROOT / "scripts/taxonomy_mappings.json"
        skill_experts_map = (
            json.loads(mappings_path.read_text(encoding="utf-8")).get("lute_skill_experts", {})
            if mappings_path.is_file() else {}
        )
        existing["lute_skills"] = _build_lute_skills_list(
            existing.get("sanbao_assignments", {}), {}, skill_experts_map
        )
        existing.setdefault("meta", {}).setdefault("counts", {})["lute_skills"] = len(existing["lute_skills"])
        OUT_PATH.write_text(json.dumps(existing, ensure_ascii=False, indent=1), encoding="utf-8")
        bridged_cnt = sum(1 for s in existing["lute_skills"] if s.get("sanbao_name"))
        print(f"refreshed {OUT_PATH} lute_skills={len(existing['lute_skills'])} bridged={bridged_cnt}")
        return

    xpert = Path(args.xpert_dir)
    snap = Path(args.sanbao_snapshot)

    # ---- L3 experts (Sanbao GitHub) ----
    registry = load_json_source(SANBAO_REPO, f"{SANBAO_EXPERTS_PREFIX}/expert-registry.json", args.no_gh)
    assignments = load_json_source(SANBAO_REPO, f"{SANBAO_EXPERTS_PREFIX}/role-assignments.json", args.no_gh)
    skill_map = load_json_source(SANBAO_REPO, f"{SANBAO_EXPERTS_PREFIX}/skill-map.json", args.no_gh)

    # ---- L1 org planes (AI-Native-Organization GitHub) ----
    org_graph = load_json_source(ORG_REPO, ORG_GRAPH_PATH, args.no_gh)

    # ---- L2 scenarios (local Sanbao snapshot md) ----
    taxonomy = parse_taxonomy_v2(snap / "docs/skill-taxonomy-v2.md")

    # ---- skill → capability supply (for expert detail) ----
    supply = {name: v.get("supply", []) for name, v in skill_map.get("skills", {}).items()}

    # ---- experts: merge registry + plane/group ----
    plane_of = {}
    for p in org_graph.get("planes", []):
        for rid in p.get("role_ids", []):
            plane_of[rid] = p["id"]
    experts = []
    for e in registry.get("experts", []):
        eid = e["id"]
        experts.append({
            "id": eid,
            "kind": e.get("roleKind"),           # AGT / MGT
            "group": e.get("group"),              # 8 domain views (MGT = null)
            "plane": plane_of.get(eid),           # PLN-* for AGT; None for MGT
            "alias": e.get("alias"),
            "display_alias": e.get("display_alias"),
            "title": e.get("title"),
            "display_mission": e.get("display_mission") or e.get("mission"),
            "principle": e.get("principle"),
            "skills": [],
            "supply": [],
        })
    # capability names per expert come from role-records (registry lacks the list)
    role_records = load_json_source(SANBAO_REPO, f"{SANBAO_EXPERTS_PREFIX}/role-records.json", args.no_gh)
    for e in experts:
        rec = role_records.get("roles", {}).get(e["id"], {})
        e["skills"] = rec.get("skills", [])
        e["supply"] = sorted({s for c in e["skills"] for s in supply.get(c, [])})

    # expert → sanbao skills 归位（来自 role-assignments roles[]）
    expert_skills = {e["id"]: [] for e in experts}
    sanbao_assignments = {}
    for name, v in assignments.get("skills", {}).items():
        role_ids = [r["id"] for r in v.get("roles", [])]
        sanbao_assignments[name] = {
            "catalog": v.get("catalog"),
            "scenario": v.get("scenario"),
            "sub": v.get("sub"),
            "roles": role_ids,
            "no_role_kind": v.get("no_role_kind"),
        }
        for rid in role_ids:
            if rid in expert_skills:
                expert_skills[rid].append({
                    "name": name, "scenario": v.get("scenario"), "sub": v.get("sub")})
    for e in experts:
        e["assigned_skills"] = sorted(expert_skills[e["id"]],
                                      key=lambda x: (x["scenario"] or "", x["name"]))

    # ---- Phase-2 mappings: tid -> experts, unmapped lute skill -> experts ----
    mappings_path = REPO_ROOT / "scripts/taxonomy_mappings.json"
    tid_experts = {}
    skill_experts_map = {}
    if mappings_path.is_file():
        m = json.loads(mappings_path.read_text(encoding="utf-8"))
        tid_experts = m.get("tid_experts", {})
        skill_experts_map = m.get("lute_skill_experts", {})

    # ---- L4/L5 xpert tids ----
    wave = json.loads((xpert / "batches/wave_plan.json").read_text(encoding="utf-8"))
    tids = []
    for t in wave["tasks"]:
        ans = parse_answer_fields(xpert / "answers" / t["tid"] / "answer.json")
        tids.append({
            "tid": t["tid"],
            "s2": t["s2"],
            "s3": t["s3"],
            "wave": t.get("wave"),
            "status": t.get("status"),
            "skill_desc": clip(ans.get("skill描述"), 200),
            "post": clip(ans.get("对应岗位"), 200),
            "experts": tid_experts.get(t["tid"], []),
        })

    # ---- xpert s2→s3 tree (reuse structure from wave_plan) ----
    tree = {}
    for t in wave["tasks"]:
        tree.setdefault(t["s2"], {}).setdefault(t["s3"], []).append(t["tid"])
    task_scenarios = [{"s2": s2, "subs": [{"s3": s3, "tids": tl} for s3, tl in subs.items()]}
                      for s2, subs in sorted(tree.items())]

    # ---- L5 lute skills ----
    alias_map = {}
    alias_path = snap / "scripts/81-mapping.json"
    if alias_path.is_file():
        alias_map = json.loads(alias_path.read_text(encoding="utf-8")).get("aliases", {})
    lute_skills = _build_lute_skills_list(sanbao_assignments, alias_map, skill_experts_map)

    out = {
        "meta": {
            "generated_by": "scripts/build_org_taxonomy.py",
            "sources": {
                "experts": f"github:{SANBAO_REPO}/assets/experts/expert-registry.json",
                "assignments": f"github:{SANBAO_REPO}/assets/experts/role-assignments.json",
                "org_graph": f"github:{ORG_REPO}/{ORG_GRAPH_PATH}",
                "taxonomy_v2": "sanbao-snapshot:dsh-overseas-skills/docs/skill-taxonomy-v2.md",
                "xpert": "xpert-repo:batches/wave_plan.json",
                "lute_csv": "layout/skills_structure.csv",
                "expert_mappings": "scripts/taxonomy_mappings.json",
            },
            "counts": {
                "orgs": len(org_graph.get("planes", [])) + 1,
                "scenarios": len(taxonomy["scenarios"]),
                "subs": sum(len(s["subs"]) for s in taxonomy["scenarios"]),
                "experts": len(experts),
                "task_s2": len(task_scenarios),
                "tids": len(tids),
                "lute_skills": len(lute_skills),
                "sanbao_assignments": len(sanbao_assignments),
            },
        },
        "orgs": [
            {"id": p["id"], "name": p["name"], "kind": "plane",
             "role_ids": p.get("role_ids", [])}
            for p in org_graph.get("planes", [])
        ] + [{"id": "MGT-LAYER", "name": "管理层（MGT）", "kind": "mgt_layer",
              "role_ids": [e["id"] for e in experts if e["kind"] == "MGT"]}],
        "scenarios": taxonomy["scenarios"],
        "experts": experts,
        "task_scenarios": task_scenarios,
        "tids": tids,
        "lute_skills": lute_skills,
        "sanbao_assignments": sanbao_assignments,
    }

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"wrote {OUT_PATH} ({OUT_PATH.stat().st_size // 1024} KB)")
    print(json.dumps(out["meta"]["counts"], ensure_ascii=False))


if __name__ == "__main__":
    main()
