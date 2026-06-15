#!/usr/bin/env python3
"""Plan L4 authorization boundaries without performing live actions."""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_production_readonly_evidence as readonly_plan  # noqa: E402


SCHEMA_VERSION = "2026-06-15.l4-authorization-boundary.v1"
PLAN_DATE = "2026-06-15"
BATCH_ID = "l4-authorization-boundary-batch3"
BOUNDARY_SCOPE = "plan-only authorization boundary; no external read or live action"
CURRENT_EVIDENCE_GRADE = "L2-fixture-or-dry-run"
MAX_GRADE_WITHOUT_AUTHORIZATION = "L3-production-read-only-preflight-only"
AUTHORIZED_GRADE = "L4-authorized-live-action"

ALLOWED_WITHOUT_AUTHORIZATION = (
    "inspect repository-local skill instructions, fixtures, references, and tests",
    "run local dry-run or fixture regression tests",
    "prepare redacted preflight checklist from user-provided readonly snapshots",
    "record blocked live actions without invoking external systems",
)
DISALLOWED_WITHOUT_AUTHORIZATION = (
    "send outreach, email, message, or notification",
    "publish to CMS, marketplace, social channel, or ad account",
    "modify price, budget, campaign, inventory, ERP, booking, supplier, PO, or contract state",
    "restore, overwrite, delete, or mutate files outside an explicit recovery authorization",
)
AUTHORIZATION_RECORD_FIELDS = (
    "request_id",
    "human_approver",
    "approved_skill",
    "approved_external_system",
    "approved_live_action",
    "approved_scope",
    "approved_time_window",
    "rollback_or_cancel_path",
    "execution_log_path",
    "human_confirm_decision",
    "human_confirm_notes",
)


@dataclass(frozen=True)
class L4BoundaryIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class L4BoundaryEntry:
    skill: str
    source_category: str
    current_evidence_grade: str
    max_grade_without_authorization: str
    authorized_grade_after_execution: str
    blocked_live_actions: list[str]
    allowed_without_authorization: list[str]
    disallowed_without_authorization: list[str]
    required_authorization_record_fields: list[str]
    preflight_evidence_sources: list[str]
    authorization_boundary: str


def skill_path(skill: str) -> str:
    return f"skills/{skill}"


def build_entry(entry: dict[str, Any]) -> L4BoundaryEntry:
    skill = str(entry["skill"])
    readonly_sources = list(entry.get("readonly_sources", []))
    blocked_actions = list(entry.get("blocked_live_actions", []))
    return L4BoundaryEntry(
        skill=skill,
        source_category=str(entry["category"]),
        current_evidence_grade=CURRENT_EVIDENCE_GRADE,
        max_grade_without_authorization=MAX_GRADE_WITHOUT_AUTHORIZATION,
        authorized_grade_after_execution=AUTHORIZED_GRADE,
        blocked_live_actions=blocked_actions,
        allowed_without_authorization=list(ALLOWED_WITHOUT_AUTHORIZATION),
        disallowed_without_authorization=list(DISALLOWED_WITHOUT_AUTHORIZATION),
        required_authorization_record_fields=list(AUTHORIZATION_RECORD_FIELDS),
        preflight_evidence_sources=sorted(
            {
                "local_skill_assets",
                "local_case_assets",
                "local_layout_catalog",
                *readonly_sources,
            }
        ),
        authorization_boundary=(
            "L4 claims require explicit human authorization plus execution log. "
            "Before that record exists, this skill remains limited to local dry-run, "
            "fixture, or repository-local readonly preflight evidence."
        ),
    )


def validate_entry(entry: L4BoundaryEntry, root: Path) -> list[L4BoundaryIssue]:
    issues: list[L4BoundaryIssue] = []
    path = skill_path(entry.skill)
    if not (root / path / "SKILL.md").is_file():
        issues.append(
            L4BoundaryIssue(
                severity="error",
                code="L4AUTH001",
                path=path,
                message="L4 skill directory or SKILL.md does not exist",
            )
        )
    if entry.source_category != "l4_requires_authorization":
        issues.append(
            L4BoundaryIssue(
                severity="error",
                code="L4AUTH002",
                path=path,
                message="entry source category must be l4_requires_authorization",
            )
        )
    if not entry.blocked_live_actions or entry.blocked_live_actions == ["none_detected_in_fixture"]:
        issues.append(
            L4BoundaryIssue(
                severity="error",
                code="L4AUTH003",
                path=path,
                message="L4 entry must expose at least one blocked live action",
            )
        )
    missing_fields = set(AUTHORIZATION_RECORD_FIELDS) - set(
        entry.required_authorization_record_fields
    )
    if missing_fields:
        issues.append(
            L4BoundaryIssue(
                severity="error",
                code="L4AUTH004",
                path=path,
                message="authorization record fields are incomplete",
            )
        )
    return issues


def build_plan(root: Path) -> dict[str, Any]:
    readonly = readonly_plan.build_plan(root)
    entries = [
        build_entry(entry)
        for entry in readonly["entries"]
        if entry["category"] == "l4_requires_authorization"
    ]
    issues: list[L4BoundaryIssue] = []
    if not entries:
        issues.append(
            L4BoundaryIssue(
                severity="error",
                code="L4AUTH000",
                path="layout/skills_structure.csv",
                message="no L4 candidates were found",
            )
        )
    for entry in entries:
        issues.extend(validate_entry(entry, root))

    blocked_action_counts: dict[str, int] = {}
    for entry in entries:
        for action in entry.blocked_live_actions:
            blocked_action_counts[action] = blocked_action_counts.get(action, 0) + 1

    return {
        "schema_version": SCHEMA_VERSION,
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "batch_id": BATCH_ID,
        "boundary_scope": BOUNDARY_SCOPE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "current_evidence_grade": CURRENT_EVIDENCE_GRADE,
        "max_grade_without_authorization": MAX_GRADE_WITHOUT_AUTHORIZATION,
        "authorized_grade_after_execution": AUTHORIZED_GRADE,
        "l4_skill_count": len(entries),
        "blocked_action_counts": dict(sorted(blocked_action_counts.items())),
        "required_authorization_record_fields": list(AUTHORIZATION_RECORD_FIELDS),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "entries": [asdict(entry) for entry in entries],
    }


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L4 授权边界 Batch3 预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l4-authorization-boundary-batch3\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    action_rows = "\n".join(
        f"| `{action}` | {count} |"
        for action, count in plan["blocked_action_counts"].items()
    )
    if not action_rows:
        action_rows = "| none | 0 |"

    entry_rows = "\n".join(
        f"| `{entry['skill']}` | `{', '.join(entry['blocked_live_actions'])}` | `{entry['max_grade_without_authorization']}` |"
        for entry in plan["entries"]
    )
    if not entry_rows:
        entry_rows = "| none | none | none |"

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in plan["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现 L4 授权边界预案阻断项。"

    required_fields = "\n".join(
        f"- `{field}`" for field in plan["required_authorization_record_fields"]
    )

    return (
        frontmatter
        + "# L4 授权边界 Batch3 预案\n\n"
        + "## 1. 边界\n\n"
        + "本预案只读取仓库本地 catalog、skill 文件和 fixture 上下文，生成 L4 授权边界台账。\n\n"
        + "它不连接外部系统，不读取生产账号，不发送、不发布、不改价、不订舱、不写库、不恢复文件，也不创建任何 live side effect。\n\n"
        + f"Batch ID: `{plan['batch_id']}`。\n\n"
        + f"未授权前最高证据等级：`{plan['max_grade_without_authorization']}`。\n\n"
        + f"授权执行后才允许声明：`{plan['authorized_grade_after_execution']}`。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- L4 skills: {plan['l4_skill_count']}\n"
        + f"- Network access required: `{plan['network_access_required']}`\n"
        + f"- External system read performed: `{plan['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{plan['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Strict gate status: {plan['strict_gate_status']}\n\n"
        + "## 3. Blocked Live Action Counts\n\n"
        + "| Blocked Action | Skill Count |\n"
        + "|---|---:|\n"
        + f"{action_rows}\n\n"
        + "## 4. L4 Skill Entries\n\n"
        + "| Skill | Blocked Live Actions | Max Grade Without Authorization |\n"
        + "|---|---|---|\n"
        + f"{entry_rows}\n\n"
        + "## 5. Required Authorization Record Fields\n\n"
        + f"{required_fields}\n\n"
        + "## 6. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 7. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/plan_l4_authorization_boundary.py --root . --strict\n"
        + "python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证 L4 授权边界完整性；不授权任何外部读取或 live action。\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    plan = build_plan(root)
    json_content = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output_json:
        output_json = args.output_json
        if not output_json.is_absolute():
            output_json = root / output_json
        write_text(output_json, json_content)
    if args.output_md:
        output_md = args.output_md
        if not output_md.is_absolute():
            output_md = root / output_md
        write_text(output_md, markdown_content)
    if not args.output_json and not args.output_md:
        print(json_content if args.json else markdown_content, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
