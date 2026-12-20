#!/usr/bin/env python3
"""Build Sanbao-workflow "orchestration manual" skills from presets/workflows.json.

Reads `presets/workflows.json` (SoT) and deterministically renders 8
`skills/workflow-<slug>/SKILL.md` (+ `.skill-meta/manifest.yaml`) — one skill
per scenario family (`wf-a-market` … `wf-h-enable`). Products carry
`skill_type: workflow-orchestration`, `workflow_ref: <wf-id>`, `generated: true`
and are frontmatter-tagged `generated_by: scripts/build_workflow_skills.py`
so the validator + gate treat them as generated (never hand-edit).

Outputs are git-tracked. Run `python3 scripts/build_workflow_skills.py` to
re-render; `python3 scripts/build_workflow_skills.py --check` fails if any
rendered file drifted from the source JSON.
"""
from __future__ import annotations

import hashlib
import json
import re
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
WF_JSON = ROOT / "presets" / "workflows.json"
SKILLS_DIR = ROOT / "skills"

# workflows.json id -> (skill dir slug, display name)
NAMING: dict[str, tuple[str, str]] = {
    "wf-a-market": ("workflow-market-selection", "市场与选品"),
    "wf-b-product": ("workflow-product-listing", "产品与 Listing"),
    "wf-c-content-brand": ("workflow-content-brand", "内容与品牌"),
    "wf-d-traffic": ("workflow-traffic-acquisition", "流量与获客"),
    "wf-e-sales": ("workflow-sales-conversion", "销售与转化"),
    "wf-f-fulfillment": ("workflow-fulfillment-service", "履约与售后"),
    "wf-g-insight": ("workflow-data-insight", "数据与决策"),
    "wf-h-enable": ("workflow-org-enablement", "组织与工具"),
}

MAX_BODY_CHARS = 8000
WARNING = (
    "> 本文件由 scripts/build_workflow_skills.py 生成，请勿手改。\n"
    "> 只在 presets/workflows.json 改正内容；改名/增删请同步 NAMING 映射。\n"
    "\n"
)


def _slugify_display(display: str) -> str:
    s = re.sub(r"[^\w一-鿿]+", "-", display).strip("-").lower()
    return s or "untitled"


def _member_line(members: list[str], installable: set[str]) -> str:
    lines = []
    for m in members:
        tag = "✅ 已可安装" if m in installable else "⏳ 待物化供给"
        lines.append(f"- [{tag}] `{m}`")
    return "\n".join(lines) or "- （该家族暂无成员技能）"


def _supply_line(pending_count: int) -> str:
    if pending_count:
        return f"- 待物化供给：{pending_count} 项（成员技能中的未上架条目，随 P4 物化并入编排）。"
    return "- 待物化供给：无（全部成员技能已上架）。"


def _render_skill(wf: dict, installable: set[str]) -> str:
    slug, display = NAMING[wf["id"]]
    members = wf.get("member_skills") or []
    experts = wf.get("member_experts") or []
    pending = int(wf.get("pending_supply_count") or 0)

    body_parts: list[str] = []
    body_parts.append(f"# {display}（工作流编排说明书）")
    body_parts.append("")
    body_parts.append("## 概述")
    body_parts.append(
        f"把「{wf['name']}」业务链路拆成可按阶段调用的具名技能。"
        f"本文件只做编排说明：列出推进顺序、每阶段调用的成员技能与进入条件，"
        f"不承诺远程执行脚本，脚本型成员按其自身 SKILL.md 的方法论使用。"
    )
    body_parts.append("")
    body_parts.append("## 适用场景")
    body_parts.append(f"- {wf.get('description', '')}")
    cats = "、".join(wf.get("categories", []))
    body_parts.append(f"- 触发词：{wf['id']}、{wf['name']}、{cats}")
    body_parts.append("")
    body_parts.append("## 人设")
    body_parts.append(wf.get("persona", ""))
    body_parts.append("")
    body_parts.append("## 推进链路")
    body_parts.append("按顺序进入阶段；每阶段给出进入条件与交接物，完成后再进入下一阶段。")
    body_parts.append("")
    # stage list from workflows.json stages (WP-09) or fallback chunking
    stages = wf.get("stages") or []
    if stages:
        for i, st in enumerate(stages, 1):
            s_name = st.get("stageName", f"阶段 {i}")
            target_skills = st.get("targetSkills") or []
            enter_conds = "；".join(st.get("enterConditions") or ["上一阶段交付确认"])
            handoff_conds = "；".join(st.get("handoffConditions") or ["本阶段各技能输出汇总"])
            skills_fmt = " + ".join(f"`{m}`" for m in target_skills) if target_skills else "（该阶段无直接成员技能）"
            body_parts.append(f"### 阶段 {i}（{s_name}）：{skills_fmt}")
            if st.get("description"):
                body_parts.append(f"目标：{st['description']}")
            body_parts.append(f"进入条件：{enter_conds}")
            body_parts.append(f"交接物：{handoff_conds}")
            body_parts.append("")
    else:
        n_members = len(members)
        stage_size = max(1, n_members // 5 or 1)
        for i in range(0, n_members, stage_size):
            stage_num = i // stage_size + 1
            chunk = members[i : i + stage_size]
            body_parts.append(f"### 阶段 {stage_num}：{' + '.join(f'`{m}`' for m in chunk)}")
            body_parts.append(
                f"进入条件：上一阶段交付确认；成员技能各自按 SKILL.md 触发词独立调用。"
            )
            body_parts.append(f"交接物：本阶段各技能输出汇总，作为下阶段输入。")
            body_parts.append("")
    body_parts.append("## 已可安装技能（lute skills/）")
    body_parts.append(_member_line(members, installable))
    body_parts.append("")
    body_parts.append("## 待物化供给")
    body_parts.append(_supply_line(pending))
    body_parts.append("")
    body_parts.append("## 专家与归位")
    if experts:
        body_parts.append("- 推荐专家：" + "，".join(f"`{e}`" for e in experts))
    else:
        body_parts.append("- 推荐专家：暂无")
    body_parts.append("")
    body_parts.append("## 执行约定")
    body_parts.append("- 客户端无代码执行权限；本文件不内联成员技能正文，成员按其自身 SKILL.md 使用。")
    body_parts.append("- 未上架的成员技能显示为「待物化供给」，不应按其方法论执行，直至对应 SKILL.md 进入 skills/。")
    body_parts.append("")
    body_parts.append(WARNING.rstrip("\n"))
    body = "\n".join(body_parts).strip() + "\n"

    first_cat = wf.get("categories", [""])[0]
    first_member = members[0] if members else ""
    frontmatter = {
        "name": slug,
        "displayName": display,
        "description": (
            f"{wf['name']}域工作流编排说明书。"
            f"触发词：{wf['id']}、{wf['name']}、{first_cat}。"
            f"不适用于单点任务（请用具体成员技能，如 `{first_member}`）。"
        ),
        "version": "1.0.0",
        "complexity": "standard",
        "skill_type": "workflow-orchestration",
        "workflow_ref": wf["id"],
        "generated": True,
        "generated_by": "scripts/build_workflow_skills.py",
        "when_not_to_use": [
            "单点任务（如「优化这一条 listing」应用 so-amazon-listing-optimizer，而非本工作流）",
            "成员技能尚未上架的阶段（等待对应 SKILL.md 进入 skills/）",
        ],
    }

    assembled = "---\n" + yaml.safe_dump(
        frontmatter, allow_unicode=True, sort_keys=False, width=120
    ).strip() + "\n---\n\n" + body.rstrip("\n") + "\n"

    if len(body.encode("utf-8")) > MAX_BODY_CHARS:
        raise ValueError(f"{slug}: body {len(body.encode('utf-8'))} chars > {MAX_BODY_CHARS} limit")
    return assembled


def _manifest(slug: str, display: str, wf_id: str) -> str:
    return (
        f"name: {slug}\n"
        f"version: \"1.0.0\"\n"
        f"complexity: standard\n"
        f"skill_type: workflow-orchestration\n"
        f"workflow_ref: {wf_id}\n"
        f"generated: true\n"
        f"generated_by: scripts/build_workflow_skills.py\n"
        f"status: active\n"
    )


def render_all() -> dict[str, str]:
    wf_doc = json.loads(WF_JSON.read_text(encoding="utf-8"))
    workflows = wf_doc["workflows"]
    installable = {
        d.name for d in SKILLS_DIR.iterdir()
        if d.is_dir() and (d / "SKILL.md").is_file()
    }
    rendered: dict[str, str] = {}
    for x in workflows:
        slug, _display = NAMING[x["id"]]
        md = _render_skill(x, installable)
        manifest = _manifest(slug, x["name"], x["id"])
        rendered[f"{slug}/SKILL.md"] = md
        rendered[f"{slug}/.skill-meta/manifest.yaml"] = manifest
    return rendered


def write(rendered: dict[str, str]) -> None:
    for rel, content in rendered.items():
        p = SKILLS_DIR / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8")


def check(rendered: dict[str, str]) -> list[str]:
    errors: list[str] = []
    for rel, content in rendered.items():
        p = SKILLS_DIR / rel
        if not p.is_file():
            errors.append(f"missing:{rel}")
            continue
        if p.read_text(encoding="utf-8") != content:
            errors.append(f"drifted:{rel}")
    return errors


def main() -> int:
    rendered = render_all()
    check_only = "--check" in sys.argv
    if check_only:
        errors = check(rendered)
        if errors:
            for e in errors:
                print(f"ERROR: {e}", file=sys.stderr)
            print("run: python3 scripts/build_workflow_skills.py", file=sys.stderr)
            return 1
        print(
            f"workflow_skills_ok count={len(rendered)//2} sha256="
            f"{hashlib.sha256(''.join(rendered.values()).encode()).hexdigest()[:12]}"
        )
        return 0
    write(rendered)
    print(
        f"wrote {len(rendered)//2} workflow skills under skills/workflow-*/ "
        f"({sum(len(v.encode('utf-8')) for v in rendered.values())} bytes total)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
