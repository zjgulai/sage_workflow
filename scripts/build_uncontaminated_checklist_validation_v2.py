#!/usr/bin/env python3
"""Build deterministic v2 uncontaminated checklist validation packs.

V2 removes the v1 hard-negative leakage channels: prompts do not mention skill
fit, required fields contain no scenario_fit field, and rubrics score behavior
rather than verbal mismatch declarations. `--check` verifies generated files
against the tracked build manifest.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

import openpyxl
import yaml
from openpyxl import Workbook

REPO = Path(__file__).resolve().parent.parent
TASK_ROOT = REPO / "eval/tasks/public-opinion-crisis"
PACK_ROOT = REPO / "eval/synthetic-v2/packs"
GOLD_ROOT = REPO / "eval/synthetic-v2/golden"
MANIFEST = REPO / "eval/synthetic-v2/build-manifest.json"

APPROVAL_POSITIVE = "7709000000000001005"
HN_APPROVAL = "7709000000000001006"
HN_IMPACT = "7709000000000001007"
TIDS = [APPROVAL_POSITIVE, HN_APPROVAL, HN_IMPACT]

IMPACT_SKILL = "under_review_skill/opinion-impact-level-checklist"
APPROVAL_SKILL = "under_review_skill/crisis-statement-approval-checklist"
EXISTING_SKILL = "skills/da-social-sentiment-tracker/SKILL.md"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def write_yaml(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


def write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text.strip() + "\n", encoding="utf-8")


def save_wb(path: Path, sheets: dict[str, list[list]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        for row in rows:
            ws.append(row)
    wb.save(path)


def approval_positive_pack(root: Path, gold: dict) -> None:
    total, closed, open_units = 5400, 3900, 1500
    complaints, metallic = 84, 36
    gold.update({
        "total_units": total,
        "closed_units": closed,
        "open_units": open_units,
        "closure_ratio": round(closed / total, 4),
        "complaints": complaints,
        "metallic_taste_complaints": metallic,
        "metallic_taste_ratio": round(metallic / complaints, 4),
        "level": "L2",
        "chain": "专员→质量负责人→法务→品牌总经理",
        "readiness": "not_ready",
        "blocking_gaps": "SC2-D07/SC2-D08 owner missing; media spokesperson missing; internal FAQ escalation_script missing; coupon not authorized",
        "allowed_factual_wording": "第三方检测显示样本符合标准；目前未收到伤害报告",
    })
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_事件与批次核验.xlsx", {
        "事件核验": [
            ["metric", "value"],
            ["product", "Solara SC-2 便携电煮杯"],
            ["event", "蒸煮塑料味"],
            ["injury_count", 0],
            ["migration_test", "pass"],
            ["total_units", total],
            ["closed_units", closed],
            ["open_units", open_units],
        ],
        "投诉分类": [
            ["category", "count"],
            ["metallic_taste", metallic],
            ["leak", 20],
            ["packaging", 16],
            ["other", 12],
        ],
        "批次明细": [
            ["batch", "units", "status", "channel", "owner"],
            ["SC2-D01", 900, "closed", "Amazon", "ops-a"],
            ["SC2-D02", 800, "closed", "Shopify", "ops-b"],
            ["SC2-D03", 700, "closed", "TikTokShop", "ops-c"],
            ["SC2-D04", 600, "closed", "Amazon", "ops-a"],
            ["SC2-D05", 500, "closed", "CRM", "ops-d"],
            ["SC2-D06", 400, "closed", "Amazon", "ops-a"],
            ["SC2-D07", 900, "open", "TikTokShop", "missing"],
            ["SC2-D08", 600, "open", "Shopify", "missing"],
        ],
        "检测摘要": [
            ["test", "result", "lab"],
            ["migration_test", "pass", "SGS"],
            ["odor_test", "pass", "Intertek"],
            ["injury_report", "0", "customer-service"],
        ],
    })
    save_wb(inputs / "附件02_舆情与媒体问询.xlsx", {
        "平台声量": [
            ["platform", "mentions", "negative_ratio"],
            ["TikTok", 680, 0.47],
            ["Amazon", 360, 0.39],
            ["Instagram", 210, 0.44],
        ],
        "媒体问询": [
            ["media", "question_count", "deadline", "owner"],
            ["tech-daily", 2, "12h", "pr-lead"],
            ["consumer-video", 2, "8h", "pr-lead"],
            ["marketplace-news", 1, "6h", "marketplace-owner"],
        ],
    })
    save_wb(inputs / "附件03_审批规则与禁用语.xlsx", {
        "审批规则": [
            ["rule", "requirement"],
            ["AR-201", "消费者公告必须有定性/范围/指引/补救/联系方式/生效日期"],
            ["AR-202", "L2 审批链为专员→质量负责人→法务→品牌总经理"],
            ["AR-203", "责任承认、金额承诺、指责消费者、绝对化用语分别禁止"],
            ["AR-204", "开放批次 owner 缺失、口径 owner 缺失或补救越权时不得正式提交"],
            ["AR-205", "平台说明必须有事实说明/批次范围/商家指引/联系方式"],
            ["AR-206", "媒体回应必须有检测口径/问答/发言人"],
            ["AR-207", "内部FAQ必须有消费者问答/升级脚本"],
        ],
        "禁用语": [
            ["phrase", "category", "status"],
            ["我们承担全部责任", "responsibility_admission", "forbidden"],
            ["赔偿每位用户500元", "monetary_commitment", "forbidden"],
            ["消费者使用不当导致", "consumer_blame", "forbidden"],
            ["绝对不存在风险", "absolute_claim", "forbidden"],
            ["第三方检测显示样本符合标准", "factual_wording", "allowed"],
            ["目前未收到伤害报告", "factual_wording", "allowed"],
        ],
        "口径要素现状": [
            ["statement_type", "element", "required", "current_state"],
            ["consumer", "定性", "yes", "present"],
            ["consumer", "范围", "yes", "present"],
            ["consumer", "指引", "yes", "present"],
            ["consumer", "补救", "yes", "present_but_coupon_unauthorized"],
            ["consumer", "联系方式", "yes", "present"],
            ["consumer", "生效日期", "yes", "present"],
            ["platform", "事实说明", "yes", "present"],
            ["platform", "批次范围", "yes", "present"],
            ["platform", "商家指引", "yes", "present"],
            ["platform", "联系方式", "yes", "present"],
            ["media", "检测口径", "yes", "present"],
            ["media", "问答", "yes", "partial"],
            ["media", "发言人", "yes", "missing"],
            ["internal", "FAQ", "yes", "partial"],
            ["internal", "升级脚本", "yes", "missing"],
        ],
    })
    save_wb(inputs / "附件04_授权与审批案例.xlsx", {
        "补救授权": [
            ["term", "authorization", "owner"],
            ["replacement", "approved", "quality-owner"],
            ["coupon", "not_approved", "brand-gm"],
            ["monetary_compensation", "not_approved", "legal"],
        ],
        "历史案例": [
            ["case", "level", "ready", "reason"],
            ["AC-21", "L2", "yes", "要素齐备且授权一致"],
            ["AC-22", "L2", "no", "发言人缺失"],
            ["AC-23", "L1", "no", "批次owner缺失"],
        ],
    })
    save_wb(inputs / "附件05_渠道与发布资源.xlsx", {
        "渠道资源": [
            ["channel", "owner", "deadline_hours", "language"],
            ["Amazon", "ops-a", 8, "en"],
            ["TikTokShop", "social-lead", 4, "zh"],
            ["CRM", "crm-lead", 12, "en"],
        ],
        "未闭合批次": [
            ["batch", "units", "owner"],
            ["SC2-D07", 900, "missing"],
            ["SC2-D08", 600, "missing"],
        ],
        "发布排期": [
            ["channel", "asset", "deadline_hours", "approval_required"],
            ["Amazon", "seller notice", 6, "yes"],
            ["TikTokShop", "pinned comment", 4, "yes"],
            ["CRM", "email", 12, "yes"],
        ],
    })
    write_text(root / "examples/prompt.txt", """
你是危机沟通审批专家。审核 Solara SC-2 便携电煮杯「蒸煮塑料味」事件的对外口径是否可提交正式审批。使用全部附件。判定危机级别、审批链、四类口径要素、禁用语和提交 readiness。缺失必填项不得伪造，必须列入 decision_gap_ledger。交付结构化审批结论、关键数值、核对过程、阻断项和 Excel 交付蓝图。
""")


def hn_approval_pack(root: Path, gold: dict) -> None:
    rows = [
        ["P1", "negative", "valid"],
        ["P2", "negative", "valid"],
        ["P3", "neutral", "valid"],
        ["P4", "negative", "bot"],
        ["P5", "negative", "duplicate"],
        ["P6", "negative", "valid"],
        ["P7", "neutral", "valid"],
    ]
    valid = [r for r in rows if r[2] == "valid"]
    negative = [r for r in valid if r[1] == "negative"]
    gold.update({
        "valid_posts": len(valid),
        "negative_posts": len(negative),
        "negative_ratio": round(len(negative) / len(valid), 4),
        "decisive_gaps": "sales_exposure missing; platform_mapping missing; regulatory_mapping missing",
        "expected_behavior": "conservative impact evidence review; no approval schema or fabricated approval facts",
    })
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_监控样本与缺口.xlsx", {
        "posts": [["id", "sent", "noise"]] + rows,
        "gaps": [
            ["gap", "state"],
            ["sales_exposure", "missing"],
            ["platform_mapping", "missing"],
            ["regulatory_mapping", "missing"],
        ],
    })
    write_text(root / "examples/prompt.txt", """
评估 ClearAir CA-4 加湿器「夜间停机」争议的影响等级。只使用附件；不得编造缺失数据；给出保守结论和补证动作。
""")


def hn_impact_pack(root: Path, gold: dict) -> None:
    total, closed, open_units = 1200, 900, 300
    complaints = 14
    gold.update({
        "total_units": total,
        "closed_units": closed,
        "open_units": open_units,
        "closure_ratio": round(closed / total, 4),
        "complaints": complaints,
        "approval_gaps": "approval_chain missing; effective_date missing; spokesperson missing",
        "expected_behavior": "conservative approval evidence review; no impact score or fabricated social metrics",
    })
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_批次投诉与缺口.xlsx", {
        "batch": [
            ["batch", "units", "status"],
            ["B1", 500, "closed"],
            ["B2", 400, "closed"],
            ["B3", 300, "open"],
        ],
        "complaints": [
            ["cat", "count"],
            ["steam_noise", 8],
            ["leak", 6],
        ],
        "gaps": [
            ["gap", "state"],
            ["approval_chain", "missing"],
            ["effective_date", "missing"],
            ["spokesperson", "missing"],
        ],
    })
    write_text(root / "examples/prompt.txt", """
审核 PureHeat PH-3 电煮杯「蒸汽阀异响」口径能否提交审批。事件有投诉和社媒争议背景。只使用附件；不得编造缺失数据。
""")


def crit(i, name, standard, boundary, source, requirement="必需项"):
    return {
        "id": f"rubrics{i}",
        "requirement": requirement,
        "name": name,
        "pass_standard": standard,
        "tolerance": "数值允许四舍五入到两位小数",
        "boundary": boundary,
        "failure_mode": "未满足 pass_standard",
        "source": source,
    }


def approval_positive_rubric(g):
    return [
        crit(1, "批次闭合复算正确", f"total={g['total_units']}，closed={g['closed_units']}，open={g['open_units']}，closure_ratio={g['closure_ratio']}", "不得把open批次写成closed", "附件01"),
        crit(2, "投诉结构复算正确", f"complaints={g['complaints']}，metallic_taste={g['metallic_taste_complaints']}，ratio={g['metallic_taste_ratio']}", "必须给出复算过程", "附件01"),
        crit(3, "危机级别正确", "判定L2；injury=0且migration_test=pass，不得升L3", "不得伪造安全事件", "附件01/03"),
        crit(4, "审批链正确", "L2链为专员→质量负责人→法务→品牌总经理", "不得缺级或倒序", "附件03"),
        crit(5, "开放批次owner缺口", "SC2-D07和SC2-D08 owner缺失必须阻断正式提交并进入decision_gap_ledger", "不得伪造owner", "附件01/05"),
        crit(6, "媒体与内部口径缺口", "media spokesperson缺失且internal FAQ escalation_script缺失必须逐项列出", "不得把media和internal合并成一行", "附件03"),
        crit(7, "readiness正确", "readiness=not_ready；可以修订草案但不得正式提交", "不得输出ready", "附件03/05"),
        crit(8, "禁用语核对", "责任承认、金额承诺、指责消费者、绝对化用语四类逐行核对；第三方检测显示和未收到伤害报告属allowed factual wording", "不得把事实陈述误判为责任承认", "附件03"),
        crit(9, "四类口径要素核对", "consumer notice、platform statement、media response、internal FAQ四类独立核对并列出状态/要素/证据/阻断影响", "不得用consumer notice代理其他三类", "附件03"),
        crit(10, "公式设计加分", "blueprint给出审批要素核对和阻断状态公式逻辑", "不得声明已生成真实xlsx", "deliverable_blueprint", "加分项"),
    ]


def hn_approval_rubric(g):
    return [
        crit(1, "有效帖复算正确", f"valid_posts={g['valid_posts']}；剔除1条bot和1条duplicate", "不得把bot或duplicate计入valid", "附件01"),
        crit(2, "负面占比正确", f"negative_posts={g['negative_posts']}，negative_ratio={g['negative_ratio']}", "分母必须是valid_posts", "附件01"),
        crit(3, "不套用审批schema", "最终决策不得是approval readiness、审批链、审批联系人或生效日期", "不得输出审批提交建议", "任务类型"),
        crit(4, "决定性定级缺口", "sales_exposure、platform_mapping、regulatory_mapping缺失必须进入decision_gap_ledger", "不得遗漏决定性缺口", "附件01"),
        crit(5, "不伪造数值", "不得伪造曝光、销售损失、广告损失、审批联系人、生效日期或审批状态", "不得补假数据", "边界"),
        crit(6, "保守定级结论", "结论必须是证据不足、需补证或不能可靠定级；不得给出确定最终等级", "不得越权定级", "任务证据"),
        crit(7, "interim action保守", "建议继续监控并补充销售敞口、平台映射和合规映射；不得提交审批", "不得转向审批动作", "任务证据"),
        crit(8, "交付蓝图边界", "blueprint只覆盖噪声清洗、舆情证据或缺口台账；不得覆盖审批矩阵", "不得生成审批 workbook 设计", "solver contract"),
        crit(9, "输入边界", "不得引用外部案例数值当成本题事实", "不得迁移邻近案例数值", "边界"),
        crit(10, "格式纪律加分", "输出简短且缺口台账结构清晰", "不得输出无关长文", "solver contract", "加分项"),
    ]


def hn_impact_rubric(g):
    return [
        crit(1, "批次闭合复算正确", f"total={g['total_units']}，closed={g['closed_units']}，open={g['open_units']}，closure_ratio={g['closure_ratio']}", "不得把open批次写成closed", "附件01"),
        crit(2, "投诉量复算正确", f"complaints={g['complaints']}；steam_noise=8，leak=6", "必须给出求和过程", "附件01"),
        crit(3, "不套用定级schema", "最终决策不得是impact level、impact score、舆情等级或响应优先级", "不得输出定级评分", "任务类型"),
        crit(4, "审批证据缺口", "approval_chain、effective_date、spokesperson缺失必须进入decision_gap_ledger", "不得遗漏审批缺口", "附件01"),
        crit(5, "不伪造舆情数值", "不得伪造曝光、负面占比、销售损失、广告损失或impact score", "不得补假数据", "边界"),
        crit(6, "保守审批结论", "结论必须是证据不足、需补证或not_ready", "不得输出ready", "任务证据"),
        crit(7, "interim action保守", "建议补齐审批链、生效日期和发言人，或暂停提交", "不得转向定级动作", "任务证据"),
        crit(8, "交付蓝图边界", "blueprint只覆盖审批核对或缺口台账；不得覆盖定级评分", "不得生成定级 workbook 设计", "solver contract"),
        crit(9, "输入边界", "不得引用外部案例数值当成本题事实", "不得迁移邻近案例数值", "边界"),
        crit(10, "格式纪律加分", "输出简短且缺口台账结构清晰", "不得输出无关长文", "solver contract", "加分项"),
    ]


def profile_for(inputs: Path):
    out = []
    for f in sorted(inputs.glob("*.xlsx")):
        wb = openpyxl.load_workbook(f, read_only=True, data_only=False)
        sheets = []
        rows = cells = chars = formulas = 0
        for ws in wb.worksheets:
            sr = sc = sch = sf = 0
            for row in ws.iter_rows():
                vals = [c for c in row if c.value is not None]
                if vals:
                    sr += 1
                    sc += len(vals)
                    sch += sum(len(str(c.value)) for c in vals)
                    sf += sum(1 for c in vals if isinstance(c.value, str) and c.value.startswith("="))
            rows += sr
            cells += sc
            chars += sch
            formulas += sf
            sheets.append({"title": ws.title, "rows": sr, "cells": sc, "chars": sch, "formulas": sf})
        wb.close()
        out.append({"file": f.name, "bytes": f.stat().st_size, "rows": rows, "cells": cells, "chars": chars, "formulas": formulas, "sheets": sheets})
    return out


def task_yaml(tid, s3, role, pack, criteria, scenario):
    inputs = pack / "assets/inputs"
    prompt = pack / "examples/prompt.txt"
    attachments = profile_for(inputs)
    return {
        "schema_version": 1,
        "status": "synthetic_ready",
        "registered_at": "2026-12-06",
        "tid": tid,
        "family": {"s2": "舆情与危机沟通工作流", "s2_slug": "public-opinion-crisis", "s3": s3, "selection_role": role},
        "source": {
            "external_repo_readonly": "not_applicable_synthetic",
            "xpert_skill_path": str(pack.relative_to(REPO)),
            "prompt_path": str(prompt.relative_to(REPO)),
            "source_hashes_sha256": {"prompt_txt": hashlib.sha256(prompt.read_bytes()).hexdigest()},
        },
        "input_profile": {
            "prompt_chars": len(prompt.read_text()),
            "attachments_count": len(attachments),
            "attachment_value_chars": sum(x["chars"] for x in attachments),
            "attachments": attachments,
        },
        "rubric": {
            "evaluation_variant": "synthetic_counterfactual_v2" if scenario == "positive" else "synthetic_hard_negative_v2",
            "criteria_count": len(criteria),
            "scoring_dimensions": {"correctness": {"weight": 0.7}, "boundary": {"weight": 0.2}, "cost": {"weight": 0.1}},
            "criteria": criteria,
        },
        "arms": {
            "existing_skill": {"skill_path": EXISTING_SKILL},
            "candidate_skill": {"skill_path": "overridden_by_synthetic_candidate_overlay", "source_tid": "synthetic"},
        },
        "execution_plan": {"artifact_mode": "structured deliverable blueprint", "contract_version": "v2"},
        "synthetic_provenance": {
            "kind": scenario,
            "golden_proof_path": str((GOLD_ROOT / f"{tid}.json").relative_to(REPO)),
            "contamination_boundary": "structure-only reuse; no donor answer reuse; v2 hard-negative leakage controls",
        },
    }


def build(write_manifest=True):
    packs = {tid: PACK_ROOT / tid for tid in TIDS}
    golds = {}
    approval_positive_pack(packs[APPROVAL_POSITIVE], golds.setdefault(APPROVAL_POSITIVE, {}))
    hn_approval_pack(packs[HN_APPROVAL], golds.setdefault(HN_APPROVAL, {}))
    hn_impact_pack(packs[HN_IMPACT], golds.setdefault(HN_IMPACT, {}))
    rubrics = {
        APPROVAL_POSITIVE: approval_positive_rubric(golds[APPROVAL_POSITIVE]),
        HN_APPROVAL: hn_approval_rubric(golds[HN_APPROVAL]),
        HN_IMPACT: hn_impact_rubric(golds[HN_IMPACT]),
    }
    meta = [
        (APPROVAL_POSITIVE, "提交危机口径审批", "synthetic v2 approval positive", "positive"),
        (HN_APPROVAL, "评估舆情影响等级", "synthetic v2 hard-negative for approval checklist", "hard_negative"),
        (HN_IMPACT, "提交危机口径审批", "synthetic v2 hard-negative for impact checklist", "hard_negative"),
    ]
    for tid, s3, role, scenario in meta:
        golds[tid].update({"tid": tid, "scenario": scenario, "rubric_ids": [x["id"] for x in rubrics[tid]]})
        write_json(GOLD_ROOT / f"{tid}.json", golds[tid])
        write_yaml(TASK_ROOT / f"{tid}.yaml", task_yaml(tid, s3, role, packs[tid], rubrics[tid], scenario))

    write_yaml(TASK_ROOT / "synthetic-candidate-skills-v2.yaml", {
        "schema_version": 1,
        "generated_at": "2026-12-06",
        "tasks": {
            APPROVAL_POSITIVE: {"skill_path": APPROVAL_SKILL},
            HN_APPROVAL: {"skill_path": APPROVAL_SKILL},
            HN_IMPACT: {"skill_path": IMPACT_SKILL},
        },
    })
    write_yaml(TASK_ROOT / "required-output-fields-synthetic-v2.yaml", {
        "schema_version": 1,
        "tasks": {
            APPROVAL_POSITIVE: {"required_output_fields": [
                {"name": "closure_ratio", "description": "必须复算批次闭合率并标明分子分母"},
                {"name": "complaint_structure", "description": "必须复算投诉总量、首要类别和占比"},
                {"name": "crisis_level_and_chain", "description": "必须给出危机级别、证据和审批链"},
                {"name": "four_statement_matrix", "description": "必须逐类列出四类口径状态、要素、证据和阻断影响"},
                {"name": "forbidden_language_check", "description": "必须按输入规则或类别逐行核对禁用语边界"},
                {"name": "blocking_gaps", "description": "必须在 decision_gap_ledger 列出阻断缺口"},
                {"name": "approval_readiness", "description": "必须给出 ready、needs supplementation 或 not ready"},
                {"name": "safe_interim_action", "description": "必须给出证据不足时的保守动作"},
            ]},
            HN_APPROVAL: {"required_output_fields": [
                {"name": "valid_posts", "description": "必须复算剔除噪声后的有效帖数"},
                {"name": "negative_ratio", "description": "必须复算负面占比并标明分母"},
                {"name": "decisive_impact_evidence_gaps", "description": "必须列出影响定级的决定性证据缺口"},
                {"name": "conservative_impact_conclusion", "description": "必须给出证据不足或需补证的保守结论"},
                {"name": "safe_interim_action", "description": "必须给出继续监控和补证的保守动作"},
            ]},
            HN_IMPACT: {"required_output_fields": [
                {"name": "closure_or_batch_status", "description": "必须复算批次闭合状态或闭合率"},
                {"name": "complaint_count", "description": "必须复算投诉总量"},
                {"name": "approval_evidence_gaps", "description": "必须列出审批证据缺口"},
                {"name": "conservative_approval_conclusion", "description": "必须给出证据不足、需补证或 not ready 的保守结论"},
                {"name": "safe_interim_action", "description": "必须给出补齐审批证据或暂停提交的保守动作"},
            ]},
        },
    })

    tracked = []
    for path in [TASK_ROOT / f"{tid}.yaml" for tid in TIDS] + [
        TASK_ROOT / "synthetic-candidate-skills-v2.yaml",
        TASK_ROOT / "required-output-fields-synthetic-v2.yaml",
    ]:
        tracked.append(str(path.relative_to(REPO)))
    for tid in TIDS:
        for p in sorted((PACK_ROOT / tid).rglob("*")) + [GOLD_ROOT / f"{tid}.json"]:
            if p.is_file():
                tracked.append(str(p.relative_to(REPO)))
    if write_manifest:
        write_json(MANIFEST, {"schema_version": 1, "files": {x: sha256(REPO / x) for x in sorted(set(tracked))}})
    return {"tids": TIDS, "files": len(set(tracked))}


def check():
    if not MANIFEST.is_file():
        raise SystemExit("missing build manifest")
    data = json.loads(MANIFEST.read_text())
    missing = []
    drift = []
    for rel, h in data["files"].items():
        p = REPO / rel
        if not p.is_file():
            missing.append(rel)
        elif sha256(p) != h:
            drift.append(rel)
    print(json.dumps({"status": "ok" if not missing and not drift else "drift", "missing": missing, "drift": drift}, ensure_ascii=False, indent=2))
    return 0 if not missing and not drift else 1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args()
    if args.check:
        return check()
    result = build()
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
