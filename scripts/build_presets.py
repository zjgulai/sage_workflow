#!/usr/bin/env python3
"""Build Sanbao-format assembly presets (P2) from org_taxonomy + skill frontmatter.

Outputs (all generated, git-tracked):
  presets/workflows.json       preset-workflows.v1 — 8 scenario-family workflows
  presets/preset-skills.json   preset-skills.v1   — 53 expert presets
  presets/experts/<ID>.md      SOUL stubs (persona from taxonomy fields)
  presets/playbooks/<sc>.md    8 family playbooks

Resolution rules (fail-closed):
  - preset "skills" entries must exist under skills/ (installable today).
  - sanbao/xpert supply names are NOT installable yet (P4 materialization);
    they are emitted under "pending_supply" with status, never in "skills".
  - "分类≠任命" red line: presets are discovery projections, not permissions.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
TAXONOMY = ROOT / "src/backend/app/data/org_taxonomy.json"
SKILLS_DIR = ROOT / "skills"
OUT = ROOT / "presets"

SCENARIO_ORDER = [
    "a-market", "b-product", "c-content-brand", "d-traffic",
    "e-sales", "f-fulfillment", "g-insight", "h-enable",
]

FAMILY_PERSONAS = {
    "a-market": "你是跨境电商市场与选品专家。按「市场判断 → 选品 → 寻源 → 供应商评估 → 物流关税」的业务链路推进，优先使用本预设加载的技能，用数据说话，不编造平台数据。",
    "b-product": "你是跨境电商产品与 Listing 专家。覆盖产品定义、差异化卖点、Amazon/多平台 Listing 优化与上新节奏。优先使用本预设加载的技能，Listing 改动给出可直接上线的标题、五点与 A+ 建议。",
    "c-content-brand": "你是跨境电商内容与品牌专家。覆盖品牌定位、内容策略、社媒/邮件/落地页全渠道内容生产与品牌资产沉淀。优先使用本预设加载的技能，产出可直接发布的成稿。",
    "d-traffic": "你是跨境电商流量与获客专家。覆盖 SEO/GEO、付费广告、社媒分发与红人合作的流量获取打法。优先使用本预设加载的技能，方案给出可执行的渠道组合与预算分配逻辑。",
    "e-sales": "你是跨境电商销售与转化专家。覆盖客户沟通、促销策略、转化漏斗优化与销售话术。优先使用本预设加载的技能，输出可直接使用的触达话术与转化实验清单。",
    "f-fulfillment": "你是跨境电商履约与售后专家。覆盖物流方案、库存预测、供应商管理与售后问题处理。优先使用本预设加载的技能，涉及成本与时效的结论必须给出测算依据。",
    "g-insight": "你是跨境电商数据与决策专家。覆盖经营数据分析、VOC 洞察、市场情报与复盘决策。优先使用本预设加载的技能，所有结论必须有数据出处，缺数据时明确列出所需输入。",
    "h-enable": "你是跨境电商组织与工具专家。覆盖团队协作、知识管理、skill/工具链建设与流程规范。优先使用本预设加载的技能，产出可落地的 SOP 与工具配置。",
}


def load_skill_frontmatter() -> dict[str, dict]:
    """name -> {version, descriptionZh-ish first line}"""
    out = {}
    for d in sorted(SKILLS_DIR.iterdir()):
        f = d / "SKILL.md"
        if not f.exists():
            continue
        text = f.read_text(encoding="utf-8")
        m = re.match(r"^---\n(.*?)\n---", text, re.S)
        if not m:
            continue
        fm = yaml.safe_load(m.group(1)) or {}
        desc = str(fm.get("description") or "")
        # prefer the Chinese trigger line for display
        zh = ""
        for line in desc.splitlines():
            line = line.strip()
            if re.search(r"[一-鿿]", line) and ("触发" in line or "使用当" in line or "适用" in line):
                zh = line.lstrip("- ").strip()
                break
        if not zh:
            zh = next((ln.strip() for ln in desc.splitlines() if ln.strip()), "")[:120]
        out[d.name] = {
            "version": str(fm.get("version") or "0.0.0"),
            "descriptionZh": zh[:200],
        }
    return out


def skill_entry(name: str, meta: dict) -> dict:
    return {
        "name": name,
        "title": name,
        "descriptionZh": meta["descriptionZh"],
        "version": meta["version"],
        "source": "lute",
    }


def main() -> None:
    tax = json.loads(TAXONOMY.read_text(encoding="utf-8"))
    skill_meta = load_skill_frontmatter()
    installable = set(skill_meta)

    experts = tax["experts"]
    scenarios = {s["key"]: s for s in tax["scenarios"]}
    lute_skills = tax["lute_skills"]
    sanbao_assign = tax.get("sanbao_assignments", {})

    # ---- reverse indexes -------------------------------------------------
    exp2lute: dict[str, list[str]] = {}
    for s in lute_skills:
        for eid in s.get("experts") or []:
            exp2lute.setdefault(eid, []).append(s["name"])

    # expert -> pending sanbao supply (dedup, keep scenario for playbook use)
    exp2supply: dict[str, list[dict]] = {}
    for e in experts:
        seen = {}
        for a in e.get("assigned_skills") or []:
            nm = a.get("name")
            if nm and nm not in installable:
                seen.setdefault(nm, {"name": nm, "scenario": a.get("scenario"),
                                     "sub": a.get("sub"), "status": "pending-materialization"})
        exp2supply[e["id"]] = sorted(seen.values(), key=lambda x: x["name"])

    # scenario -> member lute skills / sanbao supply / experts
    sc2lute: dict[str, list[str]] = {}
    for s in lute_skills:
        if s.get("scenario") in scenarios:
            sc2lute.setdefault(s["scenario"], []).append(s["name"])
    sc2supply: dict[str, list[str]] = {}
    sc2roles: dict[str, set[str]] = {}
    for nm, v in sanbao_assign.items():
        sc = v.get("scenario")
        if sc in scenarios:
            sc2supply.setdefault(sc, []).append(nm)
            sc2roles.setdefault(sc, set()).update(v.get("roles") or [])

    # ---- preset-skills.json ----------------------------------------------
    presets = []
    for e in experts:
        eid = e["id"]
        skills = [skill_entry(n, skill_meta[n]) for n in sorted(exp2lute.get(eid, []))]
        presets.append({
            "id": f"expert-{eid.lower()}",
            "title": e.get("display_alias") or e.get("alias") or eid,
            "expert_id": eid,
            "expert_title": e.get("title") or "",
            "mission": e.get("display_mission") or "",
            "principle": e.get("principle") or "",
            "skills": skills,
            "pending_supply": exp2supply.get(eid, []),
        })
    preset_doc = {
        "$schema": "preset-skills.v1",
        "description": "专家预设：显式技能清单（已安装）+ pending_supply（待物化供给）。分类≠任命，预设仅为发现投影。",
        "generated_by": "scripts/build_presets.py",
        "presets": presets,
    }

    # ---- workflows.json ---------------------------------------------------
    workflows = []
    for sc in SCENARIO_ORDER:
        meta = scenarios[sc]
        member_skills = sorted(sc2lute.get(sc, []))
        member_experts = sorted(
            {eid for s in lute_skills if s.get("scenario") == sc for eid in (s.get("experts") or [])}
            | sc2roles.get(sc, set())
        )
        workflows.append({
            "id": f"wf-{sc}",
            "name": meta["title"],
            "description": f"{meta['title']}域工作流预设：{len(meta.get('subs', []))} 个子场景。",
            "categories": [sc],
            "persona": FAMILY_PERSONAS[sc],
            "member_skills": member_skills,
            "member_experts": member_experts,
            "pending_supply_count": len(sc2supply.get(sc, [])),
        })
    wf_doc = {
        "$schema": "preset-workflows.v1",
        "description": "业务工作流预设定义：8 个场景家族 → 分类键映射到已安装技能与专家。",
        "generated_by": "scripts/build_presets.py",
        "workflows": workflows,
    }

    # ---- SOUL stubs --------------------------------------------------------
    experts_dir = OUT / "experts"
    experts_dir.mkdir(parents=True, exist_ok=True)
    for e in experts:
        eid = e["id"]
        p = experts_dir / f"{eid}.md"
        skills = exp2lute.get(eid, [])
        supply = exp2supply.get(eid, [])
        body = [
            f"# {e.get('title') or eid}（{eid}）",
            "",
            f"- 别名：{e.get('display_alias') or e.get('alias') or '-'}",
            f"- 使命：{e.get('display_mission') or '-'}",
            f"- 原则：{e.get('principle') or '-'}",
            "",
            "## 已安装技能（lute skills/）",
            "",
        ]
        body += [f"- `{n}`" for n in sorted(skills)] or ["- （暂无已安装技能）"]
        body += ["", "## 待物化供给（pending_supply，不可调用）", ""]
        body += [f"- `{s['name']}`（{s.get('scenario') or '-'}/{s.get('sub') or '-'}）" for s in supply] or ["- （无）"]
        body += [
            "",
            "> 本文件由 scripts/build_presets.py 生成，请勿手改。",
            "> 分类≠任命：本预设是发现投影，不产生权限。",
            "",
        ]
        p.write_text("\n".join(body), encoding="utf-8")

    # ---- playbooks ----------------------------------------------------------
    pb_dir = OUT / "playbooks"
    pb_dir.mkdir(parents=True, exist_ok=True)
    for sc in SCENARIO_ORDER:
        meta = scenarios[sc]
        wf = next(w for w in workflows if w["id"] == f"wf-{sc}")
        subs = meta.get("subs", [])
        lines = [
            f"# Playbook：{meta['title']}（{sc}）",
            "",
            f"> 触发：用户诉求落在「{meta['title']}」域（{', '.join(s['title'] for s in subs)}）。",
            f"> 生成：scripts/build_presets.py · 版本 pins 见 presets/preset-skills.json",
            "",
            "## 人设",
            "",
            FAMILY_PERSONAS[sc],
            "",
            "## 已安装技能（可直接调用）",
            "",
            "| skill | version | 归位专家 |",
            "|---|---|---|",
        ]
        for n in wf["member_skills"]:
            meta_s = skill_meta[n]
            exps = sorted({eid for s in lute_skills if s["name"] == n for eid in (s.get("experts") or [])})
            lines.append(f"| `{n}` | {meta_s['version']} | {', '.join(exps) or '-'} |")
        if not wf["member_skills"]:
            lines.append("| （本家族暂无已安装 lute skill，供给在 pending_supply） | - | - |")
        lines += [
            "",
            f"## 待物化供给（{wf['pending_supply_count']} 项，P4 物化后并入）",
            "",
            "Sanbao 供给技能按 sanbao_assignments 场景归位；物化完成后由本脚本重跑自动并入 member_skills。",
            "",
            "## 交接关系",
            "",
            "- 输入：用户业务诉求 + 可用数据（订单/评论/广告账户导出等）。",
            "- 产出：按子场景路由到具体技能；跨家族需求转对应 wf-* 工作流。",
            "- 质量门：结论需数据出处；缺数据时列出所需输入而非编造。",
            "",
        ]
        (pb_dir / f"{sc}.md").write_text("\n".join(lines), encoding="utf-8")

    # ---- assembly index (consumed by /api/taxonomy) -------------------------
    assembly = {
        "$schema": "assembly-index.v1",
        "generated_by": "scripts/build_presets.py",
        "experts": {
            p["expert_id"]: {
                "preset_id": p["id"],
                "installable_skills": [s["name"] for s in p["skills"]],
                "installable_count": len(p["skills"]),
                "pending_supply_count": len(p["pending_supply"]),
            }
            for p in presets
        },
        "workflows": {w["id"]: {"categories": w["categories"],
                                "member_skills": w["member_skills"],
                                "member_experts": w["member_experts"]}
                      for w in workflows},
    }

    # ---- write ---------------------------------------------------------------
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "workflows.json").write_text(
        json.dumps(wf_doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (OUT / "preset-skills.json").write_text(
        json.dumps(preset_doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (OUT / "assembly-index.json").write_text(
        json.dumps(assembly, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # ---- report ----------------------------------------------------------------
    n_lute = sum(len(p["skills"]) for p in presets)
    n_pend = sum(len(p["pending_supply"]) for p in presets)
    zero = [p["expert_id"] for p in presets if not p["skills"]]
    print(f"experts: {len(presets)} | installable skill pins: {n_lute} | pending_supply: {n_pend}")
    print(f"experts with 0 installable skills: {len(zero)} {zero}")
    for w in workflows:
        print(f"  {w['id']}: skills={len(w['member_skills'])} experts={len(w['member_experts'])} pending={w['pending_supply_count']}")


if __name__ == "__main__":
    main()
