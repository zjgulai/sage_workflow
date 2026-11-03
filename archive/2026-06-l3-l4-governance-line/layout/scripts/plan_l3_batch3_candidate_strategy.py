#!/usr/bin/env python3
"""Plan Batch 3 L3 candidates that require user-provided read-only exports."""

import argparse
import json
import sys
from collections import Counter
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import build_l3_readonly_evidence_registry as evidence_registry  # noqa: E402
import plan_production_readonly_evidence as readonly_plan  # noqa: E402


STRATEGY_SCHEMA_VERSION = "2026-06-13.l3-batch3-candidate-strategy.v1"
STRATEGY_DATE = "2026-06-13"
STRATEGY_ID = "user-provided-readonly-batch3"
STRATEGY_MODE = "candidate-pool-only"
CURRENT_EVIDENCE_GRADE = "L2-fixture-or-dry-run"
TARGET_EVIDENCE_GRADE = "L3-production-read-only"
DEFAULT_RECOMMENDED_BATCH_SIZE = 8
USER_PROVIDED_PREFIX = "user_provided"
ALLOWED_USER_PROVIDED_SOURCES = (
    "user_provided_bi_snapshot",
    "user_provided_platform_export_snapshot",
    "user_provided_readonly_crawl_report",
    "user_provided_readonly_export",
    "user_provided_readonly_query_result",
    "user_provided_review_export",
    "user_provided_search_console_export",
    "user_provided_social_listening_export",
    "user_provided_warehouse_snapshot",
)
REQUIRED_EXPORT_MANIFEST_FIELDS = (
    "source_type",
    "source_system",
    "export_owner",
    "export_created_at",
    "redaction_summary",
    "row_count_or_record_count",
    "schema_or_column_manifest",
    "source_file_size_bytes",
    "sha256",
    "side_effect_confirmed_false",
    "contains_no_direct_identifiers",
)
REDACTION_RULES = (
    "remove personal names, emails, phones, addresses, payment data, session tokens, API keys, cookies, and credentials",
    "remove or pseudonymize order IDs, customer IDs, profile IDs, account IDs, and ticket IDs",
    "aggregate customer, review, and social text when sample size is below 10 records",
    "keep only read-only export snapshots, query results, crawl reports, or BI snapshots supplied by the user",
    "preserve schema, row count, timestamp, checksum, and redaction summary for auditability",
)
PROHIBITED_SOURCES = (
    "raw customer records with direct identifiers",
    "auth/session material or credentials",
    "live platform account access performed by this script",
    "mutable approval, publish, send, pricing, logistics, inventory, supplier, restore, or ad-account operation logs",
    "external production database access performed by this script",
)
FORBIDDEN_CLAIMS = (
    "do not claim live production execution",
    "do not claim customer approval or business authorization",
    "do not claim platform mutation, publishing, sending, repricing, booking, restore, or database write",
    "do not promote a candidate to L3 until a redacted export manifest is actually supplied and validated",
)
GENERIC_PROHIBITED_ACTIONS = (
    "no external system connection",
    "no platform account login",
    "no production database query by the script",
    "no unredacted customer or account data ingestion",
    "no write/send/publish/price/booking/restore/approval mutation",
)
SKILL_FAMILY_PRIORITY = {
    "cbec-": 0,
    "gtm-": 1,
    "mkt-": 2,
    "pp-": 3,
    "seo-": 4,
    "da-": 5,
    "ecom-": 6,
    "company-": 7,
    "cross-border-": 8,
    "data-": 9,
    "scm-": 10,
    "so-": 11,
    "voc-": 12,
    "com-": 13,
}


@dataclass(frozen=True)
class Batch3StrategyIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class Batch3Candidate:
    skill: str
    candidate_status: str
    current_evidence_grade: str
    target_evidence_grade_after_redacted_export: str
    readonly_sources: list[str]
    user_provided_sources: list[str]
    blocked_live_actions: list[str]
    redaction_profile: list[str]
    source_acceptance_requirements: list[str]
    required_export_manifest_fields: list[str]
    prohibited_actions: list[str]
    forbidden_claims: list[str]
    next_evidence_step: str


def is_l3_candidate(entry: dict[str, Any]) -> bool:
    return entry["category"] == "l3_candidate_readonly"


def user_provided_sources(entry: dict[str, Any]) -> list[str]:
    return sorted(
        source
        for source in entry["readonly_sources"]
        if source.startswith(USER_PROVIDED_PREFIX)
    )


def has_user_provided_source(entry: dict[str, Any]) -> bool:
    return bool(user_provided_sources(entry))


def live_actions(entry: dict[str, Any]) -> list[str]:
    return [
        action
        for action in entry["blocked_live_actions"]
        if action != "none_detected_in_fixture"
    ]


def covered_skills_from_registry(registry: dict[str, Any]) -> set[str]:
    covered: set[str] = set()
    for package in registry.get("packages", []):
        covered.update(str(skill) for skill in package.get("skill_names", []) if skill)
    return covered


def remaining_l3_entries(
    plan: dict[str, Any],
    covered_skills: set[str],
) -> list[dict[str, Any]]:
    return [
        entry
        for entry in plan["entries"]
        if is_l3_candidate(entry) and entry["skill"] not in covered_skills
    ]


def skill_family_rank(skill_name: str) -> int:
    for prefix, rank in SKILL_FAMILY_PRIORITY.items():
        if skill_name.startswith(prefix):
            return rank
    return len(SKILL_FAMILY_PRIORITY)


def redaction_burden(sources: list[str]) -> int:
    high_burden_sources = {
        "user_provided_review_export",
        "user_provided_social_listening_export",
        "user_provided_warehouse_snapshot",
        "user_provided_readonly_query_result",
    }
    return len(sources) + sum(source in high_burden_sources for source in sources)


def candidate_priority(candidate: Batch3Candidate) -> tuple[int, int, int, str]:
    return (
        len(candidate.blocked_live_actions),
        redaction_burden(candidate.user_provided_sources),
        skill_family_rank(candidate.skill),
        candidate.skill,
    )


def redaction_profile_for(sources: list[str]) -> list[str]:
    profiles: list[str] = []
    if "user_provided_platform_export_snapshot" in sources:
        profiles.append("platform_export_snapshot_redaction")
    if "user_provided_review_export" in sources:
        profiles.append("review_text_and_customer_voice_redaction")
    if "user_provided_social_listening_export" in sources:
        profiles.append("social_listening_text_redaction")
    if {
        "user_provided_bi_snapshot",
        "user_provided_readonly_query_result",
        "user_provided_warehouse_snapshot",
    }.intersection(sources):
        profiles.append("analytics_snapshot_and_query_result_redaction")
    if {
        "user_provided_readonly_crawl_report",
        "user_provided_search_console_export",
    }.intersection(sources):
        profiles.append("seo_crawl_and_search_console_redaction")
    return profiles or ["generic_user_provided_readonly_export_redaction"]


def acceptance_requirements_for(sources: list[str]) -> list[str]:
    requirements = [
        "source is supplied as a local redacted file or bounded snapshot by the user",
        "source manifest declares read-only provenance and side_effect_confirmed_false",
        "manifest includes checksum, timestamp, owner, row count, schema summary, and redaction summary",
        "source contains no credentials, session material, payment data, or direct personal identifiers",
        "candidate remains L2 until a validator records the supplied source manifest",
    ]
    if "user_provided_review_export" in sources or "user_provided_social_listening_export" in sources:
        requirements.append(
            "free-text customer/review/social content is aggregated, truncated, or pseudonymized before use"
        )
    if "user_provided_readonly_query_result" in sources:
        requirements.append(
            "query result includes query description and confirms it was supplied by the user, not executed by this script"
        )
    return requirements


def build_candidate(entry: dict[str, Any]) -> Batch3Candidate:
    sources = user_provided_sources(entry)
    actions = live_actions(entry)
    prohibited_actions = sorted(set(GENERIC_PROHIBITED_ACTIONS + tuple(actions)))
    return Batch3Candidate(
        skill=entry["skill"],
        candidate_status="requires_user_provided_redacted_export",
        current_evidence_grade=CURRENT_EVIDENCE_GRADE,
        target_evidence_grade_after_redacted_export=TARGET_EVIDENCE_GRADE,
        readonly_sources=list(entry["readonly_sources"]),
        user_provided_sources=sources,
        blocked_live_actions=actions,
        redaction_profile=redaction_profile_for(sources),
        source_acceptance_requirements=acceptance_requirements_for(sources),
        required_export_manifest_fields=list(REQUIRED_EXPORT_MANIFEST_FIELDS),
        prohibited_actions=prohibited_actions,
        forbidden_claims=list(FORBIDDEN_CLAIMS),
        next_evidence_step=(
            "wait for a user-provided redacted read-only export manifest; then validate it "
            "in a separate evidence package before claiming L3-production-read-only"
        ),
    )


def counter_dict(values: list[str]) -> dict[str, int]:
    return dict(sorted(Counter(values).items()))


def source_type_counts(candidates: list[Batch3Candidate]) -> dict[str, int]:
    return counter_dict(
        [source for candidate in candidates for source in candidate.user_provided_sources]
    )


def live_action_counts(candidates: list[Batch3Candidate]) -> dict[str, int]:
    return counter_dict(
        [action for candidate in candidates for action in candidate.blocked_live_actions]
    )


def build_issues(
    *,
    source_plan: dict[str, Any],
    registry: dict[str, Any],
    covered_skills: set[str],
    remaining_l3_count: int,
    pure_local_remaining_count: int,
    user_provided_candidate_count: int,
) -> list[Batch3StrategyIssue]:
    issues: list[Batch3StrategyIssue] = []
    if source_plan["blocking_issue_count"] > 0:
        issues.append(
            Batch3StrategyIssue(
                severity="error",
                code="B3STRAT001",
                path="layout/scripts/plan_production_readonly_evidence.py",
                message=(
                    "source readonly evidence plan has blocking issue count "
                    f"{source_plan['blocking_issue_count']}"
                ),
            )
        )
    if registry["strict_gate_status"] != "pass":
        issues.append(
            Batch3StrategyIssue(
                severity="error",
                code="B3STRAT002",
                path="docs/workflows/workflow-l3-readonly-evidence-package-registry-data-stable.json",
                message="existing L3 read-only evidence registry must pass before Batch 3 candidate planning",
            )
        )
    if not covered_skills:
        issues.append(
            Batch3StrategyIssue(
                severity="error",
                code="B3STRAT003",
                path="docs/workflows/workflow-l3-readonly-evidence-package-registry-data-stable.json",
                message="Batch 3 strategy requires at least one registered Batch 1/2 covered skill",
            )
        )
    if pure_local_remaining_count > 0:
        issues.append(
            Batch3StrategyIssue(
                severity="error",
                code="B3STRAT004",
                path="layout/scripts/plan_l3_readonly_evidence_collection.py",
                message=(
                    "pure repository-local L3 candidates remain; complete local-only collection "
                    "before opening user-provided Batch 3 governance"
                ),
            )
        )
    if remaining_l3_count > 0 and user_provided_candidate_count == 0:
        issues.append(
            Batch3StrategyIssue(
                severity="error",
                code="B3STRAT005",
                path="layout/scripts/plan_production_readonly_evidence.py",
                message="remaining L3 candidates exist but none require user-provided read-only sources",
            )
        )
    return issues


def build_strategy(
    root: Path,
    *,
    recommended_batch_size: int = DEFAULT_RECOMMENDED_BATCH_SIZE,
) -> dict[str, Any]:
    source_plan = readonly_plan.build_plan(root)
    registry = evidence_registry.build_registry(root)
    covered_skills = covered_skills_from_registry(registry)
    remaining_entries = remaining_l3_entries(source_plan, covered_skills)
    pure_local_remaining = [
        entry for entry in remaining_entries if not has_user_provided_source(entry)
    ]
    user_provided_entries = [
        entry for entry in remaining_entries if has_user_provided_source(entry)
    ]
    candidates = [build_candidate(entry) for entry in user_provided_entries]
    recommended = sorted(candidates, key=candidate_priority)[:recommended_batch_size]
    issues = build_issues(
        source_plan=source_plan,
        registry=registry,
        covered_skills=covered_skills,
        remaining_l3_count=len(remaining_entries),
        pure_local_remaining_count=len(pure_local_remaining),
        user_provided_candidate_count=len(candidates),
    )

    return {
        "schema_version": STRATEGY_SCHEMA_VERSION,
        "created": STRATEGY_DATE,
        "updated": STRATEGY_DATE,
        "strategy_id": STRATEGY_ID,
        "strategy_mode": STRATEGY_MODE,
        "current_evidence_grade": CURRENT_EVIDENCE_GRADE,
        "target_evidence_grade_after_redacted_export": TARGET_EVIDENCE_GRADE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_plan_schema_version": source_plan["schema_version"],
        "registry_schema_version": registry["schema_version"],
        "registry_package_count": registry["package_count"],
        "covered_skill_count": len(covered_skills),
        "covered_skills": sorted(covered_skills),
        "source_l3_candidate_count": source_plan["category_counts"][
            "l3_candidate_readonly"
        ],
        "remaining_l3_candidate_count": len(remaining_entries),
        "pure_repository_local_remaining_count": len(pure_local_remaining),
        "pure_repository_local_remaining_skills": sorted(
            entry["skill"] for entry in pure_local_remaining
        ),
        "user_provided_candidate_count": len(candidates),
        "recommended_batch_size": recommended_batch_size,
        "recommended_candidate_count": len(recommended),
        "source_type_counts": source_type_counts(candidates),
        "live_action_counts": live_action_counts(candidates),
        "allowed_user_provided_sources": list(ALLOWED_USER_PROVIDED_SOURCES),
        "required_export_manifest_fields": list(REQUIRED_EXPORT_MANIFEST_FIELDS),
        "redaction_rules": list(REDACTION_RULES),
        "prohibited_sources": list(PROHIBITED_SOURCES),
        "forbidden_claims": list(FORBIDDEN_CLAIMS),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "recommended_batch3_candidates": [asdict(candidate) for candidate in recommended],
        "candidate_pool": [asdict(candidate) for candidate in candidates],
    }


def render_count_rows(counts: dict[str, int]) -> str:
    if not counts:
        return "| none | 0 |"
    return "\n".join(f"| `{name}` | {count} |" for name, count in counts.items())


def render_candidate_rows(candidates: list[dict[str, Any]]) -> str:
    if not candidates:
        return "| none | none | none | none |"
    return "\n".join(
        "| `{skill}` | `{sources}` | `{actions}` | `{status}` |".format(
            skill=candidate["skill"],
            sources=", ".join(candidate["user_provided_sources"]),
            actions=", ".join(candidate["blocked_live_actions"]) or "none_detected",
            status=candidate["candidate_status"],
        )
        for candidate in candidates
    )


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现 Batch 3 候选池策略阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_markdown(strategy: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 用户提供只读导出候选池策略\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-candidate-strategy\n"
            "status: stable\n"
            f"created: {STRATEGY_DATE}\n"
            f"updated: {STRATEGY_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 用户提供只读导出候选池策略\n\n"
        + "## 1. 证据边界\n\n"
        + "本策略由 `layout/scripts/plan_l3_batch3_candidate_strategy.py` 读取本地 L3 预案和本地证据包 registry 生成。\n\n"
        + f"当前证据等级：`{strategy['current_evidence_grade']}`。\n\n"
        + "本策略只定义候选池、脱敏要求、验收字段和禁止动作；不读取外部系统，不连接平台账号，不接收未脱敏客户数据，不执行发送、发布、改价、订舱、库存、供应商、恢复、审批或写入动作。候选对象在用户提供脱敏只读导出并通过单独 validator 前，不得声明为 `L3-production-read-only`。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Strategy ID: `{strategy['strategy_id']}`\n"
        + f"- Strategy mode: `{strategy['strategy_mode']}`\n"
        + f"- Registry package count: {strategy['registry_package_count']}\n"
        + f"- Covered skills: {strategy['covered_skill_count']}\n"
        + f"- Source L3 candidates: {strategy['source_l3_candidate_count']}\n"
        + f"- Remaining L3 candidates: {strategy['remaining_l3_candidate_count']}\n"
        + f"- Pure repository-local remaining: {strategy['pure_repository_local_remaining_count']}\n"
        + f"- User-provided candidates: {strategy['user_provided_candidate_count']}\n"
        + f"- Recommended candidate count: {strategy['recommended_candidate_count']}\n"
        + f"- Network access required: `{strategy['network_access_required']}`\n"
        + f"- External system read performed: `{strategy['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{strategy['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {strategy['blocking_issue_count']}\n"
        + f"- Strict gate status: {strategy['strict_gate_status']}\n\n"
        + "## 3. 推荐 Batch 3 首批候选\n\n"
        + "| Skill | User-provided sources | Blocked live actions | Status |\n"
        + "|---|---|---|---|\n"
        + f"{render_candidate_rows(strategy['recommended_batch3_candidates'])}\n\n"
        + "## 4. User-provided Source Counts\n\n"
        + "| Source type | Count |\n"
        + "|---|---:|\n"
        + f"{render_count_rows(strategy['source_type_counts'])}\n\n"
        + "## 5. Live Action Risk Counts\n\n"
        + "| Live action risk | Count |\n"
        + "|---|---:|\n"
        + f"{render_count_rows(strategy['live_action_counts'])}\n\n"
        + "## 6. Redaction Gate\n\n"
        + "允许的用户提供来源：`"
        + "`, `".join(strategy["allowed_user_provided_sources"])
        + "`。\n\n"
        + "必须随导出提交的 manifest 字段：`"
        + "`, `".join(strategy["required_export_manifest_fields"])
        + "`。\n\n"
        + "禁止来源包括未脱敏客户记录、凭证/session、由脚本执行的平台登录或生产查询、可变更操作日志和任何 live side effect 证据冒充 L3。\n\n"
        + "## 7. Gate Issues\n\n"
        + f"{render_issue_rows(strategy['issues'])}\n\n"
        + "## 8. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict\n"
        + "python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict\n"
        + "python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证 Batch 3 候选池策略；不生成用户导出证据包，也不授权任何 live action。\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--recommended-batch-size", type=int, default=DEFAULT_RECOMMENDED_BATCH_SIZE)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    strategy = build_strategy(
        root,
        recommended_batch_size=args.recommended_batch_size,
    )
    json_content = json.dumps(strategy, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(strategy, include_frontmatter=args.frontmatter)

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
        if args.json:
            print(json_content, end="")
        else:
            print(markdown_content, end="")

    if args.strict and strategy["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
