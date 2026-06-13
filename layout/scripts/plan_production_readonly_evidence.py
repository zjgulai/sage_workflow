#!/usr/bin/env python3
"""Plan production read-only evidence collection without touching external systems."""

import argparse
import csv
import json
import re
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


PLAN_SCHEMA_VERSION = "2026-06-13.readonly-plan.v1"
PLAN_DATE = "2026-06-13"
EVIDENCE_GRADE = "L2-fixture-or-dry-run"
MUTATION_MODE = "plan-only"
READONLY_CATEGORIES = (
    "l3_candidate_readonly",
    "l2_fixture_only",
    "l4_requires_authorization",
)

L4_NAME_MARKERS = (
    "automation",
    "cold-email",
    "email-sequence",
    "paid-ads",
    "ppc",
    "price-monitor",
    "inventory",
    "logistics",
    "supplier",
    "launch-strategy",
    "social-content",
    "file-history-manager",
)
L2_NAME_MARKERS = (
    "logo-designer",
    "marketing-content-suite",
    "ad-creative",
    "copywriting",
    "gtm-strategy-planner",
    "viral-video-analyzer",
    "ai-product-designer",
    "scenario-product-scout",
)
READONLY_NAME_MARKERS = (
    "analyzer",
    "audit",
    "research",
    "tracker",
    "processor",
    "report",
    "insight",
    "extractor",
    "chunker",
    "normalizer",
    "bucketer",
    "doctor",
    "eval",
    "manage",
    "opt",
    "creator",
    "hub",
)
SIDE_EFFECT_MARKERS = {
    "send": "external_send",
    "sent": "external_send",
    "publish": "publish_or_cms_mutation",
    "published": "publish_or_cms_mutation",
    "post": "publish_or_cms_mutation",
    "cms": "publish_or_cms_mutation",
    "budget": "budget_or_campaign_mutation",
    "campaign": "budget_or_campaign_mutation",
    "ppc": "ad_account_mutation",
    "ad account": "ad_account_mutation",
    "price": "price_or_repricing_mutation",
    "reprice": "price_or_repricing_mutation",
    "booking": "carrier_or_logistics_mutation",
    "booked": "carrier_or_logistics_mutation",
    "carrier": "carrier_or_logistics_mutation",
    "fba": "carrier_or_logistics_mutation",
    "shipment": "carrier_or_logistics_mutation",
    "inventory": "inventory_or_erp_mutation",
    "erp": "inventory_or_erp_mutation",
    "supplier": "supplier_or_purchase_order_mutation",
    "purchase order": "supplier_or_purchase_order_mutation",
    " po ": "supplier_or_purchase_order_mutation",
    "restore": "file_restore_or_recovery_mutation",
    "recovery": "file_restore_or_recovery_mutation",
    "delete": "destructive_file_mutation",
    "write": "production_write",
    "mutation": "production_write",
    "approval": "approval_required",
    "authorized": "approval_required",
    "live side effect": "approval_required",
}
READONLY_SOURCE_MARKERS = {
    "query": "user_provided_readonly_query_result",
    "queried": "user_provided_readonly_query_result",
    "read": "user_provided_readonly_export",
    "export": "user_provided_readonly_export",
    "crawl": "user_provided_readonly_crawl_report",
    "search console": "user_provided_search_console_export",
    "review": "user_provided_review_export",
    "social": "user_provided_social_listening_export",
    "warehouse": "user_provided_warehouse_snapshot",
    "bi": "user_provided_bi_snapshot",
    "schema": "local_schema_or_case_assets",
    "knowledge": "local_knowledge_assets",
    "skill": "local_skill_assets",
    "catalog": "local_layout_catalog",
    "index": "local_layout_index",
}


@dataclass(frozen=True)
class ReadonlyEvidenceIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class ReadonlyEvidenceEntry:
    skill: str
    category: str
    current_evidence_grade: str
    proposed_max_grade_without_authorization: str
    readonly_sources: list[str]
    blocked_live_actions: list[str]
    promotion_conditions: list[str]
    classification_reason: str


def load_catalog(root: Path) -> list[dict[str, str]]:
    catalog_path = root / "layout" / "skills_structure.csv"
    with catalog_path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


def rel(path: Path, root: Path) -> str:
    return path.relative_to(root).as_posix()


def read_skill_text(skill_dir: Path) -> str:
    skill_md = skill_dir / "SKILL.md"
    if not skill_md.exists():
        return ""
    return skill_md.read_text(encoding="utf-8")


def load_fixture_payloads(skill_dir: Path) -> list[dict[str, Any]]:
    payloads: list[dict[str, Any]] = []
    for fixture_path in sorted((skill_dir / "tests" / "cases").glob("*/golden-fixture.json")):
        try:
            payload = json.loads(fixture_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            continue
        if isinstance(payload, dict):
            payloads.append(payload)
    return payloads


def flatten_fixture_text(payloads: list[dict[str, Any]]) -> str:
    chunks: list[str] = []
    for payload in payloads:
        for key in (
            "contract_type",
            "evidence_grade",
            "evidence_boundary",
            "required_output_fields",
            "contract_rules",
            "threshold_rules",
            "schema_requirements",
            "routing_sequence",
            "failure_modes",
            "forbidden_claims",
        ):
            value = payload.get(key)
            if isinstance(value, str):
                chunks.append(value)
            elif isinstance(value, list):
                chunks.extend(str(item) for item in value)
    return " ".join(chunks).lower()


def marker_present(text: str, marker: str) -> bool:
    if marker.strip() != marker:
        return marker in f" {text} "
    pattern = rf"(?<![a-z0-9]){re.escape(marker)}(?![a-z0-9])"
    return re.search(pattern, text) is not None


def marker_hits(text: str, markers: dict[str, str]) -> list[str]:
    hits = sorted({label for marker, label in markers.items() if marker_present(text, marker)})
    return hits


def readonly_sources_for(skill_name: str, row: dict[str, str], evidence_text: str) -> list[str]:
    text = " ".join(
        [
            skill_name,
            row.get("business_domain", ""),
            row.get("tech_type", ""),
            row.get("description", ""),
            evidence_text,
        ]
    ).lower()
    sources = {"local_skill_assets", "local_case_assets", "local_layout_catalog"}
    for marker, source in READONLY_SOURCE_MARKERS.items():
        if marker_present(text, marker):
            sources.add(source)
    if skill_name.startswith(("kee-", "lute-skills-", "lute-llm", "com-")):
        sources.update({"local_knowledge_assets", "local_layout_index"})
    if any(marker_present(text, term) for term in ("amazon", "ecommerce", "seo", "shop", "platform")):
        sources.add("user_provided_platform_export_snapshot")
    return sorted(sources)


def blocked_live_actions_for(skill_name: str, evidence_text: str) -> list[str]:
    text = f" {skill_name} {evidence_text} ".lower().replace("-", " ")
    actions = marker_hits(text, SIDE_EFFECT_MARKERS)
    return actions or ["none_detected_in_fixture"]


def classify_skill(skill_name: str, row: dict[str, str], evidence_text: str) -> tuple[str, str]:
    lowered_name = skill_name.lower()
    joined = f"{lowered_name} {row.get('description', '').lower()} {evidence_text}"
    if any(marker in lowered_name for marker in L4_NAME_MARKERS):
        return (
            "l4_requires_authorization",
            "core workflow name indicates external send, publish, pricing, logistics, inventory, supplier, restore, or ad-account mutation risk",
        )
    if any(marker in lowered_name for marker in L2_NAME_MARKERS):
        return (
            "l2_fixture_only",
            "core output is creative, strategic, or generative and cannot be proven by read-only observation alone",
        )
    if any(marker in joined for marker in READONLY_NAME_MARKERS):
        return (
            "l3_candidate_readonly",
            "core output can be compared with local assets or user-provided read-only exports without mutation",
        )
    return (
        "l2_fixture_only",
        "no reliable read-only evidence source is implied by current local metadata",
    )


def promotion_conditions_for(category: str) -> list[str]:
    if category == "l3_candidate_readonly":
        return [
            "read-only source file or local repository artifact is named explicitly",
            "evidence snapshot includes source path, timestamp, and owner-provided provenance",
            "no write, send, publish, price, booking, restore, approval, or platform mutation occurs",
            "result remains labeled L3-production-read-only and does not imply authorization",
        ]
    if category == "l4_requires_authorization":
        return [
            "do not execute live action during L3 evidence collection",
            "collect only read-only preflight evidence when available",
            "require explicit user authorization and execution log before any L4 claim",
            "keep approval records and side-effect logs in a separate L4 ledger",
        ]
    return [
        "retain L2-fixture-or-dry-run label",
        "collect user review or rubric evidence separately when useful",
        "do not promote creative, strategic, or synthetic output to production evidence",
    ]


def proposed_max_grade(category: str) -> str:
    if category == "l3_candidate_readonly":
        return "L3-production-read-only"
    return EVIDENCE_GRADE


def inspect_skill(root: Path, row: dict[str, str]) -> tuple[ReadonlyEvidenceEntry, list[ReadonlyEvidenceIssue]]:
    skill_name = row["name"]
    skill_dir = root / "skills" / skill_name
    payloads = load_fixture_payloads(skill_dir)
    skill_text = read_skill_text(skill_dir).lower()
    evidence_text = f"{flatten_fixture_text(payloads)} {skill_text}"
    category, reason = classify_skill(skill_name, row, evidence_text)
    readonly_sources = readonly_sources_for(skill_name, row, evidence_text)
    blocked_live_actions = blocked_live_actions_for(skill_name, evidence_text)

    issues: list[ReadonlyEvidenceIssue] = []
    if category not in READONLY_CATEGORIES:
        issues.append(
            ReadonlyEvidenceIssue(
                severity="error",
                code="PRO001",
                path=rel(skill_dir, root),
                message=f"unknown readonly evidence category: {category}",
            )
        )
    if not payloads:
        issues.append(
            ReadonlyEvidenceIssue(
                severity="error",
                code="PRO002",
                path=rel(skill_dir, root),
                message="missing golden fixture context for readonly evidence planning",
            )
        )
    if category == "l4_requires_authorization" and blocked_live_actions == ["none_detected_in_fixture"]:
        issues.append(
            ReadonlyEvidenceIssue(
                severity="error",
                code="PRO003",
                path=rel(skill_dir, root),
                message="L4 candidate must expose at least one blocked live action",
            )
        )

    return (
        ReadonlyEvidenceEntry(
            skill=skill_name,
            category=category,
            current_evidence_grade=EVIDENCE_GRADE,
            proposed_max_grade_without_authorization=proposed_max_grade(category),
            readonly_sources=readonly_sources,
            blocked_live_actions=blocked_live_actions,
            promotion_conditions=promotion_conditions_for(category),
            classification_reason=reason,
        ),
        issues,
    )


def build_plan(root: Path) -> dict[str, Any]:
    entries: list[ReadonlyEvidenceEntry] = []
    issues: list[ReadonlyEvidenceIssue] = []
    for row in load_catalog(root):
        entry, skill_issues = inspect_skill(root, row)
        entries.append(entry)
        issues.extend(skill_issues)

    category_counts = {
        category: sum(entry.category == category for entry in entries)
        for category in READONLY_CATEGORIES
    }
    return {
        "schema_version": PLAN_SCHEMA_VERSION,
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "evidence_grade": EVIDENCE_GRADE,
        "mutation_mode": MUTATION_MODE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "total_skills": len(entries),
        "classified_skill_count": len(entries),
        "category_counts": category_counts,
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
            "title: 生产只读证据采集预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: production-readonly-evidence-plan\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    category_rows = "\n".join(
        f"| `{category}` | {count} |" for category, count in plan["category_counts"].items()
    )
    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in plan["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现只读证据预案阻断项。"

    return (
        frontmatter
        + "# 生产只读证据采集预案\n\n"
        + "## 1. 证据边界\n\n"
        + "本预案由 `layout/scripts/plan_production_readonly_evidence.py` 读取仓库本地文件生成。\n\n"
        + f"当前证据等级：`{plan['evidence_grade']}`。\n\n"
        + "本预案只做分类和后续证据路径规划；不连接外部系统，不读取生产账号，不发送、不发布、不改价、不订舱、不写库、不恢复文件，也不创建任何 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Total skills: {plan['total_skills']}\n"
        + f"- Classified skills: {plan['classified_skill_count']}\n"
        + f"- Mutation mode: `{plan['mutation_mode']}`\n"
        + f"- Network access required: `{plan['network_access_required']}`\n"
        + f"- External system read performed: `{plan['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{plan['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Strict gate status: {plan['strict_gate_status']}\n\n"
        + "## 3. 分类统计\n\n"
        + "| Category | Count |\n"
        + "|---|---:|\n"
        + f"{category_rows}\n\n"
        + "## 4. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 5. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict\n"
        + "python3 layout/scripts/validate_golden_fixtures.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证预案完整性；不替代真实生产只读探测，也不授权任何 live action。\n"
    )


def write_report(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--markdown", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    plan = build_plan(root)

    if args.json:
        output = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output:
        output_path = args.output
        if not output_path.is_absolute():
            output_path = root / output_path
        write_report(output_path, output)
    else:
        print(output, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
