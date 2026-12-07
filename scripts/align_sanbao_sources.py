#!/usr/bin/env python3
"""Sanbao 三方对齐：目录名 → canonical skill 正文位置（ADR-0003 M0/P0-2）。

方1 Sanbao manifest（skills/81-skills/fullstack/marketing/generic/extra 六份，~377 名）
方2 skill管理治理账本（trial-home/library-backup-writeback-*/writeback-receipt.json
    + library-backup-rename-* 目录名）→ governed canonical 版本指针
方3 正文候选根扫描 → candidates[]

候选根（全部只读）：
  career-library   ~/project/Sage_hub/Career/skill-library/skills   NNNNN-<name>/
  skill-lib-genspark  ~/技能库/skills-genspark                     <name>/
  skill-lib-qoder     ~/技能库/skills-Qoder                        *<name>*--*.md
  voa-accio        ~/project/Sage_hub/VOA/skills/Accio_Skills       <name>/
  sage-pilot       ~/project/Sage_hub/Sage/assets/experts/pilot-skills <name>/
  sanbao-backup    dsh-overseas-skills/backup/{pre-81,intake-2026-09/overwritten} <name>/

状态机：
  governed   有 writeback 回执 → canonical=受治理版本
  resolved   全根仅 1 个 exact 候选 → canonical=该候选
  ambiguous  >1 候选且无 governed → canonical=null，待人工裁决
  missing    0 候选 → 待确认退役/改名

用法:
  python3 scripts/align_sanbao_sources.py [--sanbao-manifest-dir PATH]
      [--skill-mgmt-dir PATH] [--career-dir PATH] [--skill-lib-dir PATH]
      [--voa-dir PATH] [--sage-pilot-dir PATH] [--out PATH]
"""
import argparse
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
from skills._shared.market_compiler import LUTE_TO_SANBAO_BRIDGE, ALL_LUTE_PREFIXES  # noqa: E402

OUT_PATH = REPO_ROOT / "assets/sanbao-alignment.json"

DEFAULTS = {
    "sanbao_manifest": REPO_ROOT / "sources" / "sanbao" / "dsh-overseas-skills",
    "skill_mgmt": REPO_ROOT / "sources" / "asset-alignment" / "sage-skill-manager-trial-home",
    "career": REPO_ROOT / "sources" / "asset-alignment" / "career-skill-library" / "skills",
    "skill_lib": REPO_ROOT / "sources" / "asset-alignment" / "shill-library",
    "voa": REPO_ROOT / "sources" / "asset-alignment" / "voa-accio",
    "sage_pilot": REPO_ROOT / "sources" / "asset-alignment" / "sage-pilot",
    "sanbao_backup": REPO_ROOT / "sources" / "asset-alignment" / "sanbao-backup",
}

SANBAO_MANIFESTS = [
    "skills.json", "81-skills.json", "fullstack-skills.json",
    "marketing-skills.json", "generic-skills.json", "extra-skills.json",
]

NUM_PREFIX = re.compile(r"^\d+[-_]")
SLUG_RE = re.compile(r"^[a-z0-9][a-z0-9._-]*$")
GENERIC_SEGMENTS = {
    "skills", "skills-genspark", "skills-qoder", "skill", "kimi", "manus",
    "official", "references", "scripts", "examples", "assets", "tests",
    "eval-reports", "docs", "src", "lib", "capabilities",
}


def norm(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def display_path(path: Path) -> str:
    try:
        return path.resolve().relative_to(REPO_ROOT.resolve()).as_posix()
    except (OSError, ValueError):
        return str(path)


def strip_num(s: str) -> str:
    return NUM_PREFIX.sub("", s)


def load_sanbao(manifest_dir: Path):
    """name -> meta，跨六份 manifest 去重并合并批次。"""
    out = {}
    order = []
    for fname in SANBAO_MANIFESTS:
        f = manifest_dir / "manifest" / fname
        if not f.is_file():
            f = manifest_dir / fname
        if not f.is_file():
            continue
        try:
            data = json.loads(f.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        skills = data.get("skills") if isinstance(data, dict) else None
        if not isinstance(skills, list):
            continue
        batch = fname.replace(".json", "")
        for s in skills:
            if not isinstance(s, dict) or not s.get("name"):
                continue
            n = s["name"]
            if n not in out:
                out[n] = {
                    "title": s.get("title") or n,
                    "category": s.get("category") or "",
                    "categoryTitle": s.get("categoryTitle") or "",
                    "toolBacked": bool(s.get("toolBacked")),
                    "manifest_batches": [],
                }
                order.append(n)
            if batch not in out[n]["manifest_batches"]:
                out[n]["manifest_batches"].append(batch)
            if not out[n]["category"] and s.get("category"):
                out[n]["category"] = s["category"]
                out[n]["categoryTitle"] = s.get("categoryTitle") or ""
    return {n: out[n] for n in order}


def index_career(root: Path):
    """slug(去数字前缀) -> [dir names]"""
    idx = {}
    if not root.is_dir():
        return idx
    for p in root.iterdir():
        if not p.is_dir():
            continue
        slug = strip_num(p.name)
        idx.setdefault(slug, []).append(p.name)
    return idx


def index_genspark(root: Path):
    idx = {}
    if not root.is_dir():
        return idx
    for p in root.iterdir():
        if p.is_dir():
            idx.setdefault(p.name, []).append(p.name)
    return idx


def index_qoder(root: Path):
    """slug -> [filenames]；文件名形如 <slug>--official_<hash>.md"""
    idx = {}
    if not root.is_dir():
        return idx
    for p in root.iterdir():
        if not p.is_file() or not p.name.endswith(".md"):
            continue
        stem = p.name[:-3]
        slug = stem.split("--")[0]
        slug = strip_num(slug)
        idx.setdefault(slug, []).append(p.name)
    return idx


def index_simple(root: Path):
    idx = {}
    if not root.is_dir():
        return idx
    for p in root.iterdir():
        if p.is_dir():
            idx.setdefault(p.name, []).append(p.name)
    return idx


def skill_slug_from_relpath(rel: str):
    """从 writeback relPath 提取 skill 目录名。

    skills-genspark/text-to-speech/SKILL.md            -> text-to-speech
    skills/kimi/skills/humanizer-zh/references/x.md     -> humanizer-zh
    """
    parts = [p for p in rel.split("/") if p]
    if len(parts) < 2:
        return None
    fname = parts[-1]
    known_sub = {"references", "scripts", "examples", "assets", "tests",
                 "eval-reports", "docs"}
    # 文件在 skill 根：取父目录段
    if fname in ("SKILL.md", "README.md", "LICENSE", "CHANGELOG.md"):
        cand = parts[-2]
    else:
        # 找首个已知子目录，其前一段即 skill 目录
        cand = None
        for i, p in enumerate(parts[:-1]):
            if p in known_sub and i > 0:
                cand = parts[i - 1]
                break
        if cand is None:
            cand = parts[-2]
    if cand in GENERIC_SEGMENTS or not SLUG_RE.match(cand):
        return None
    return strip_num(cand)


def load_governed(trial_home: Path):
    """slug -> {backup, relPath, at}（取最新回执）。"""
    governed = {}
    wb_root = trial_home
    if not wb_root.is_dir():
        return governed
    for d in wb_root.iterdir():
        if not d.is_dir() or not d.name.startswith("library-backup-writeback-"):
            continue
        receipt = d / "writeback-receipt.json"
        if not receipt.is_file():
            continue
        try:
            data = json.loads(receipt.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        at = data.get("at") or ""
        for ch in data.get("changes") or []:
            rel = ch.get("relPath") or ""
            slug = skill_slug_from_relpath(rel)
            if not slug:
                continue
            cur = governed.get(slug)
            if cur is None or at > cur["at"]:
                governed[slug] = {
                    "backup": display_path(d),
                    "relPath": rel,
                    "at": at,
                    "applied": bool(data.get("applied")),
                }
    return governed


def load_rename_events(trial_home: Path):
    """rename backup 目录名列表（信息性，方向不明）。"""
    names = []
    if not trial_home.is_dir():
        return names
    for d in trial_home.iterdir():
        if d.is_dir() and "rename" in d.name:
            names.append(d.name)
    return names


def _build_lute_native_map() -> dict[str, str]:
    """Map Sanbao canonical/bridged skill names -> existing Lute `skills/<dir>`."""
    skills_dir = REPO_ROOT / "skills"
    mapping: dict[str, str] = {}
    if not skills_dir.is_dir():
        return mapping
    for d in sorted(skills_dir.iterdir()):
        if not d.is_dir() or not (d / "SKILL.md").is_file():
            continue
        lname = d.name
        mapping[lname] = f"skills/{lname}"
        if lname in LUTE_TO_SANBAO_BRIDGE:
            mapping[LUTE_TO_SANBAO_BRIDGE[lname]] = f"skills/{lname}"
        for p in ALL_LUTE_PREFIXES:
            if lname.startswith(p):
                mapping.setdefault(lname[len(p):], f"skills/{lname}")
    return mapping


def _enrich_existing_alignment(out_path: Path) -> None:
    """Deterministically disambiguate existing `sanbao-alignment.json` using Lute-81 bridge & root priority."""
    data = json.loads(out_path.read_text(encoding="utf-8"))
    entries = data.get("entries", {})
    lute_map = _build_lute_native_map()
    tier_order = ("sage-pilot", "skill-lib-genspark", "voa-accio", "sanbao-backup-pre81", "sanbao-backup-intake")

    counts = {"already-in-lute": 0, "governed": 0, "resolved": 0, "ambiguous": 0, "missing": 0}
    for name, entry in entries.items():
        n = norm(name)
        lute_rel = lute_map.get(name) or lute_map.get(n)
        if lute_rel:
            entry["status"] = "already-in-lute"
            entry["canonical"] = {"path": lute_rel, "via": "lute-native-bridge"}
        elif entry.get("governed"):
            entry["status"] = "governed"
        else:
            cands = entry.get("candidates") or []
            non_qoder = [c for c in cands if c.get("root") != "skill-lib-qoder"]
            picked = None
            for root_tag in tier_order:
                hits = [c for c in non_qoder if c.get("root") == root_tag]
                if len(hits) == 1:
                    picked = (hits[0]["path"], f"tier-priority:{root_tag}")
                    break
            if picked is None:
                career_hits = [c for c in non_qoder if c.get("root") == "career-library"]
                if len(career_hits) == 1 and len(non_qoder) == 1:
                    picked = (career_hits[0]["path"], "single-package-candidate")
            if picked is not None:
                entry["status"] = "resolved"
                entry["canonical"] = {"path": picked[0], "via": picked[1]}
            elif len(cands) == 1:
                entry["status"] = "resolved"
                entry["canonical"] = {"path": cands[0]["path"], "via": "single-candidate"}
            elif len(cands) > 1:
                entry["status"] = "ambiguous"
                entry["canonical"] = None
            else:
                entry["status"] = "missing"
                entry["canonical"] = None
        counts[entry["status"]] = counts.get(entry["status"], 0) + 1

    data.setdefault("meta", {})["counts"] = counts
    roots_list = data["meta"].get("candidate_roots", [])
    if "lute-native" not in roots_list:
        data["meta"]["candidate_roots"] = ["lute-native", *roots_list]
    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"enriched {out_path} -> {counts}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sanbao-manifest-dir", dest="sanbao_manifest", default=str(DEFAULTS["sanbao_manifest"]))
    ap.add_argument("--skill-mgmt-dir", dest="skill_mgmt", default=str(DEFAULTS["skill_mgmt"]))
    ap.add_argument("--career-dir", dest="career", default=str(DEFAULTS["career"]))
    ap.add_argument("--skill-lib-dir", dest="skill_lib", default=str(DEFAULTS["skill_lib"]))
    ap.add_argument("--voa-dir", dest="voa", default=str(DEFAULTS["voa"]))
    ap.add_argument("--sage-pilot-dir", dest="sage_pilot", default=str(DEFAULTS["sage_pilot"]))
    ap.add_argument("--sanbao-backup-dir", dest="sanbao_backup", default=str(DEFAULTS["sanbao_backup"]))
    ap.add_argument("--out", default=str(OUT_PATH))
    ap.add_argument("--enrich-existing", action="store_true",
                    help="Disambiguate existing alignment JSON in-place with Lute-81 bridge and tier precedence")
    args = ap.parse_args()

    if args.enrich_existing and Path(args.out).is_file():
        _enrich_existing_alignment(Path(args.out))
        return

    sanbao = load_sanbao(Path(args.sanbao_manifest))
    print(f"sanbao names: {len(sanbao)}")

    career = Path(args.career)
    career_idx = index_career(career)
    print(f"career index: {len(career_idx)} slugs")

    skill_lib = Path(args.skill_lib)
    genspark_idx = index_genspark(skill_lib / "skills-genspark")
    qoder_idx = index_qoder(skill_lib / "skills-Qoder")
    print(f"genspark: {len(genspark_idx)}  qoder: {len(qoder_idx)}")

    voa_idx = index_simple(Path(args.voa))
    pilot_idx = index_simple(Path(args.sage_pilot))

    snap = Path(args.sanbao_backup)
    pre81_idx = index_simple(snap / "pre-81")
    intake_idx = index_simple(snap / "intake-2026-09" / "overwritten")

    governed = load_governed(Path(args.skill_mgmt))
    rename_events = load_rename_events(Path(args.skill_mgmt))
    print(f"governed slugs: {len(governed)}  rename events: {len(rename_events)}")

    # 候选根注册表：slug -> (root_tag, abs_path)
    roots = [
        ("career-library", career, career_idx),
        ("skill-lib-genspark", skill_lib / "skills-genspark", genspark_idx),
        ("skill-lib-qoder", skill_lib / "skills-Qoder", qoder_idx),
        ("voa-accio", Path(args.voa), voa_idx),
        ("sage-pilot", Path(args.sage_pilot), pilot_idx),
        ("sanbao-backup-pre81", snap / "pre-81", pre81_idx),
        ("sanbao-backup-intake", snap / "intake-2026-09" / "overwritten", intake_idx),
    ]

    entries = {}
    stats = {"governed": 0, "resolved": 0, "ambiguous": 0, "missing": 0}
    for name, meta in sanbao.items():
        n = norm(name)
        candidates = []
        for tag, base, idx in roots:
            hits = idx.get(n) or idx.get(name) or idx.get(strip_num(name))
            if hits:
                for h in hits:
                    candidates.append({
                        "root": tag,
                        "path": display_path(base / h),
                        "match": "exact",
                    })
        # norm 兜底：索引键也做 norm 比对（处理大小写/连字符差异）
        if not candidates:
            for tag, base, idx in roots:
                for slug, hits in idx.items():
                    if norm(slug) == n:
                        for h in hits:
                            candidates.append({
                                "root": tag,
                                "path": display_path(base / h),
                                "match": "normalized",
                            })

        gov = governed.get(n) or governed.get(name)
        renames = [d for d in rename_events if n in norm(d) or name in d]

        entry = {
            "sanbao": meta,
            "candidates": candidates,
            "governed": gov,
            "rename_events": renames,
            "canonical": None,
            "status": "missing",
        }
        if gov:
            entry["status"] = "governed"
            entry["canonical"] = {
                "path": gov["relPath"],
                "via": "governed-writeback",
                "backup": gov["backup"],
                "at": gov["at"],
            }
        elif len(candidates) == 1:
            entry["status"] = "resolved"
            entry["canonical"] = {
                "path": candidates[0]["path"],
                "via": "single-candidate",
            }
        elif len(candidates) > 1:
            entry["status"] = "ambiguous"
        stats[entry["status"]] += 1
        entries[name] = entry

    out = {
        "meta": {
            "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "generator": "scripts/align_sanbao_sources.py",
            "adr": "docs/adr/ADR-0003-skill-lifecycle-full-program.md",
            "counts": stats,
            "candidate_roots": [r[0] for r in roots],
        },
        "entries": entries,
    }
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"wrote {out_path}")
    print(f"  status: {stats}")
    amb = [n for n, e in entries.items() if e["status"] == "ambiguous"]
    miss = [n for n, e in entries.items() if e["status"] == "missing"]
    print(f"  ambiguous sample: {amb[:8]}")
    print(f"  missing sample: {miss[:8]}")


if __name__ == "__main__":
    main()
