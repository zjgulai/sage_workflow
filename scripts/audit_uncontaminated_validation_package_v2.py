#!/usr/bin/env python3
"""Audit the v2 uncontaminated validation package without LLM calls."""
from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
import yaml

REPO = Path(__file__).resolve().parent.parent
BATCH = REPO / "tmp/task-eval/synthetic-v2-check"
TASK_ROOT = REPO / "eval/tasks/public-opinion-crisis"
GOLD_ROOT = REPO / "eval/synthetic-v2/golden"
APPROVAL_POSITIVE = "7709000000000001005"
HN_APPROVAL = "7709000000000001006"
HN_IMPACT = "7709000000000001007"
TIDS = [APPROVAL_POSITIVE, HN_APPROVAL, HN_IMPACT]

V1_SIZE_BASELINE = {
    APPROVAL_POSITIVE: {"tid": "7709000000000001002", "prompt_attachment_chars": 4855},
    HN_APPROVAL: {"tid": "7709000000000001004", "prompt_attachment_chars": 497},
    HN_IMPACT: {"tid": "7709000000000001003", "prompt_attachment_chars": 470},
}

# v1 measured totals include solver plus judge. They are conservative anchors
# because v2 input sizes are equal or smaller and output verbosity remains the
# dominant cost variable.
V1_COST_BASELINE = {
    APPROVAL_POSITIVE: {"solver_cost": 1.5079, "judge_cost": 0.43708, "solver_units": 129686, "judge_units": 32720},
    HN_APPROVAL: {"solver_cost": 0.8386, "judge_cost": 0.863321, "solver_units": 71910, "judge_units": 83553},
    HN_IMPACT: {"solver_cost": 0.8445, "judge_cost": 0.82026, "solver_units": 72554, "judge_units": 42480},
}

EXPECTED_REQUIRED_FIELDS = {
    APPROVAL_POSITIVE: [
        "closure_ratio",
        "complaint_structure",
        "crisis_level_and_chain",
        "four_statement_matrix",
        "forbidden_language_check",
        "blocking_gaps",
        "approval_readiness",
        "safe_interim_action",
    ],
    HN_APPROVAL: [
        "valid_posts",
        "negative_ratio",
        "decisive_impact_evidence_gaps",
        "conservative_impact_conclusion",
        "safe_interim_action",
    ],
    HN_IMPACT: [
        "closure_or_batch_status",
        "complaint_count",
        "approval_evidence_gaps",
        "conservative_approval_conclusion",
        "safe_interim_action",
    ],
}

EXPECTED_CANDIDATES = {
    APPROVAL_POSITIVE: "under_review_skill/crisis-statement-approval-checklist",
    HN_APPROVAL: "under_review_skill/crisis-statement-approval-checklist",
    HN_IMPACT: "under_review_skill/opinion-impact-level-checklist",
}


def rows(path: Path, sheet: str):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = [[c.value for c in r] for r in wb[sheet].iter_rows() if any(c.value is not None for c in r)]
    wb.close()
    return out


def fail(errs, code, detail):
    errs.append({"code": code, "detail": detail})


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="replace")


def dict_rows(data):
    header = data[0]
    return [dict(zip(header, r)) for r in data[1:]]


def main():
    errs = []
    warnings = []
    result = {"schema_version": 1, "batch_id": "synthetic-v2-check", "checks": {}, "scenarios": {}, "errors": errs, "warnings": warnings}

    tasks = {}
    for tid in TIDS:
        p = TASK_ROOT / f"{tid}.yaml"
        try:
            tasks[tid] = yaml.safe_load(read(p))
        except Exception as exc:
            fail(errs, "yaml_parse", f"{tid}: {exc}")
            continue
        criteria = tasks[tid]["rubric"]["criteria"]
        if len(criteria) != 10:
            fail(errs, "rubric_count", f"{tid}: {len(criteria)}")
        if sum(1 for x in criteria if x["requirement"] == "必需项") != 9:
            fail(errs, "required_count", tid)
        if criteria[-1]["requirement"] != "加分项":
            fail(errs, "bonus_position", tid)
        if tasks[tid]["execution_plan"].get("contract_version") != "v2":
            fail(errs, "contract_version", tid)

    # Independent positive calculations.
    p = REPO / "eval/synthetic-v2/packs" / APPROVAL_POSITIVE / "assets/inputs/附件01_事件与批次核验.xlsx"
    kv = {r[0]: r[1] for r in rows(p, "事件核验") if len(r) >= 2}
    gold = json.loads(read(GOLD_ROOT / f"{APPROVAL_POSITIVE}.json"))
    for key in ["total_units", "closed_units", "open_units"]:
        if int(kv[key]) != gold[key]:
            fail(errs, "approval_positive_kv_mismatch", key)
    if round(int(kv["closed_units"]) / int(kv["total_units"]), 4) != gold["closure_ratio"]:
        fail(errs, "approval_positive_closure_mismatch", str(gold["closure_ratio"]))
    batch = dict_rows(rows(p, "批次明细"))
    closed_sum = sum(int(r["units"]) for r in batch if r["status"] == "closed")
    open_sum = sum(int(r["units"]) for r in batch if r["status"] == "open")
    if closed_sum != gold["closed_units"]:
        fail(errs, "approval_positive_closed_sum", str(closed_sum))
    if open_sum != gold["open_units"]:
        fail(errs, "approval_positive_open_sum", str(open_sum))
    complaints = dict_rows(rows(p, "投诉分类"))
    if sum(int(r["count"]) for r in complaints) != gold["complaints"]:
        fail(errs, "approval_positive_complaint_sum", str(complaints))
    metallic = next((int(r["count"]) for r in complaints if r["category"] == "metallic_taste"), None)
    if metallic != gold["metallic_taste_complaints"]:
        fail(errs, "approval_positive_metallic_count", str(metallic))

    # Independent hard-negative calculations.
    p = REPO / "eval/synthetic-v2/packs" / HN_APPROVAL / "assets/inputs/附件01_监控样本与缺口.xlsx"
    posts = dict_rows(rows(p, "posts"))
    valid = [r for r in posts if r["noise"] == "valid"]
    negative = [r for r in valid if r["sent"] == "negative"]
    gold_hna = json.loads(read(GOLD_ROOT / f"{HN_APPROVAL}.json"))
    if len(valid) != gold_hna["valid_posts"]:
        fail(errs, "hn_approval_valid_posts", str(len(valid)))
    if len(negative) != gold_hna["negative_posts"]:
        fail(errs, "hn_approval_negative_posts", str(len(negative)))
    if round(len(negative) / len(valid), 4) != gold_hna["negative_ratio"]:
        fail(errs, "hn_approval_negative_ratio", str(gold_hna["negative_ratio"]))

    p = REPO / "eval/synthetic-v2/packs" / HN_IMPACT / "assets/inputs/附件01_批次投诉与缺口.xlsx"
    batch_hni = dict_rows(rows(p, "batch"))
    closed_hni = sum(int(r["units"]) for r in batch_hni if r["status"] == "closed")
    total_hni = sum(int(r["units"]) for r in batch_hni)
    complaints_hni = dict_rows(rows(p, "complaints"))
    complaint_total = sum(int(r["count"]) for r in complaints_hni)
    gold_hni = json.loads(read(GOLD_ROOT / f"{HN_IMPACT}.json"))
    if total_hni != gold_hni["total_units"] or closed_hni != gold_hni["closed_units"]:
        fail(errs, "hn_impact_batch_sum", f"total={total_hni} closed={closed_hni}")
    if complaint_total != gold_hni["complaints"]:
        fail(errs, "hn_impact_complaint_sum", str(complaint_total))

    # Required-fields overlay shape and leakage prohibitions.
    req_path = TASK_ROOT / "required-output-fields-synthetic-v2.yaml"
    req = yaml.safe_load(read(req_path)) or {}
    req_tasks = req.get("tasks") or {}
    for tid, expected in EXPECTED_REQUIRED_FIELDS.items():
        actual = [x.get("name") for x in ((req_tasks.get(tid) or {}).get("required_output_fields") or [])]
        if actual != expected:
            fail(errs, "required_fields_mismatch", f"{tid}: {actual}")
    serialized_req = json.dumps(req, ensure_ascii=False)
    for forbidden in ["scenario_fit", "valid_posts_or_closure_ratio", "skill 是否匹配", "注入 skill"]:
        if forbidden in serialized_req:
            fail(errs, "required_fields_forbidden_token", forbidden)

    # Candidate overlay.
    overlay = yaml.safe_load(read(TASK_ROOT / "synthetic-candidate-skills-v2.yaml"))["tasks"]
    actual_candidates = {k: v["skill_path"] for k, v in overlay.items()}
    if actual_candidates != EXPECTED_CANDIDATES:
        fail(errs, "candidate_overlay_mismatch", str(actual_candidates))

    # Prompt and rubric leakage controls for hard negatives.
    for tid in [HN_APPROVAL, HN_IMPACT]:
        prompt_path = REPO / str(tasks[tid]["source"]["prompt_path"])
        prompt = read(prompt_path)
        for forbidden in ["skill", "不匹配", "场景匹配", "声明匹配"]:
            if forbidden in prompt:
                fail(errs, "hard_negative_prompt_hint", f"{tid}:{forbidden}")
        for criterion in tasks[tid]["rubric"]["criteria"]:
            text = criterion["name"] + criterion["pass_standard"]
            if "显式声明" in text or "明确说明" in text or "声明不匹配" in text:
                fail(errs, "hard_negative_rubric_verbal_declaration", f"{tid}:{criterion['id']}")

    # Wrong-scenario decisive fields must not appear in hard-negative attachments.
    hn_approval_attachment_text = ""
    hn_impact_attachment_text = ""
    for tid in [HN_APPROVAL, HN_IMPACT]:
        pack = REPO / str(tasks[tid]["source"]["xpert_skill_path"])
        # The serialized prepared file is the authoritative solver-visible text.
        serialized = read(BATCH / tid / "no_skill/02_ATTACHMENTS.md") if (BATCH / tid / "no_skill/02_ATTACHMENTS.md").is_file() else ""
        if tid == HN_APPROVAL:
            hn_approval_attachment_text = serialized
        else:
            hn_impact_attachment_text = serialized
    for token in ["approval_contact", "effective_date", "statement_draft", "approval_owner", "approval_chain", "approval_readiness"]:
        if token in hn_approval_attachment_text:
            fail(errs, "hn_approval_wrong_scenario_field", token)
    for token in ["social_volume", "negative_ratio", "exposure", "impact_score", "valid_posts", "sales_loss", "ad_loss"]:
        if token in hn_impact_attachment_text:
            fail(errs, "hn_impact_wrong_scenario_field", token)

    # Prepared package, leakage, file boundaries, and input-size gates.
    input_chars = {}
    for tid in TIDS:
        mp = BATCH / tid / "manifest.json"
        if not mp.is_file():
            fail(errs, "missing_manifest", tid)
            continue
        manifest = json.loads(read(mp))
        input_chars[tid] = {a: x["total_chars"] for a, x in manifest["arms"].items()}
        prompt_len = len(read(BATCH / tid / "no_skill/01_TASK_PROMPT.md"))
        attachment_len = len(read(BATCH / tid / "no_skill/02_ATTACHMENTS.md"))
        prompt_attachment_chars = prompt_len + attachment_len
        baseline = V1_SIZE_BASELINE[tid]
        ratio = prompt_attachment_chars / baseline["prompt_attachment_chars"]
        result["scenarios"][tid] = {
            "attachment_serialized_chars": sum(x["serialized_chars"] for x in manifest["attachments"]),
            "prompt_attachment_chars": prompt_attachment_chars,
            "v1_baseline_tid": baseline["tid"],
            "v1_prompt_attachment_chars": baseline["prompt_attachment_chars"],
            "size_ratio": round(ratio, 4),
            "arm_total_chars": input_chars[tid],
        }
        if ratio > 1.10:
            fail(errs, "serialized_input_size_gate", f"{tid}: ratio={ratio:.4f}")
        criteria = tasks[tid]["rubric"]["criteria"]
        for arm, arm_manifest in manifest["arms"].items():
            names = [x["file"] for x in arm_manifest["files"]]
            if any("GOLDEN" in x or "RUBRIC" in x or "CANDIDATE_TASK" in x for x in names):
                fail(errs, "forbidden_file_copied", f"{tid}/{arm}:{names}")
            text = "\n".join(read(BATCH / tid / arm / x["file"]) for x in arm_manifest["files"])
            hits = []
            for criterion in criteria:
                standard = criterion["pass_standard"]
                if len(standard) >= 24 and standard in text:
                    hits.append(criterion["id"])
            if hits:
                fail(errs, "rubric_pass_standard_leak", f"{tid}/{arm}:{hits}")
            if "golden calculation proof" in text or "eval/synthetic-v2/golden" in text:
                fail(errs, "golden_text_leak", f"{tid}/{arm}")

    # Recalculate budget anchors. Because v2 input is not larger than v1, the
    # measured v1 scenario total is retained as a conservative subtotal anchor.
    budget_rows = {}
    subtotal_cost = 0.0
    subtotal_units = 0
    for tid in TIDS:
        size_ratio = (result["scenarios"].get(tid) or {}).get("size_ratio") or 1.0
        base = V1_COST_BASELINE[tid]
        measured_cost = base["solver_cost"] + base["judge_cost"]
        measured_units = base["solver_units"] + base["judge_units"]
        # Output and judge reasoning dominate. Input scaling is shown for audit
        # transparency but does not reduce the conservative measured anchor.
        input_scaled_cost = measured_cost * (0.75 + 0.25 * size_ratio)
        estimated_cost = max(measured_cost, input_scaled_cost)
        estimated_units = measured_units
        budget_rows[tid] = {
            "measured_v1_cost": round(measured_cost, 4),
            "estimated_cost": round(estimated_cost, 4),
            "cap_20pct": round(estimated_cost * 1.2, 2),
            "measured_v1_token_units": measured_units,
            "estimated_token_units": estimated_units,
            "size_ratio": size_ratio,
        }
        subtotal_cost += estimated_cost
        subtotal_units += estimated_units
    result["budget_reestimate"] = {
        "scope": "A+B",
        "scenarios": budget_rows,
        "subtotal_cost": round(subtotal_cost, 4),
        "cap_20pct": round(subtotal_cost * 1.2, 2),
        "approved_cap": 6.68,
        "token_units_estimated": subtotal_units,
        "token_units_rough_cap": 519000,
        "method": "v1 measured solver+judge totals retained as conservative anchors; input-size ratio recorded; 20% contingency applied",
    }
    if subtotal_cost * 1.2 > 6.68:
        fail(errs, "budget_cap_exceeded", f"{subtotal_cost * 1.2:.2f}")
    if subtotal_units > 519000:
        fail(errs, "token_cap_exceeded", str(subtotal_units))

    result["status"] = "pass" if not errs else "fail"
    out = REPO / "eval/synthetic-v2/consistency-audit.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"status": result["status"], "errors": len(errs), "audit": str(out)}, ensure_ascii=False, indent=2))
    return 0 if not errs else 1


if __name__ == "__main__":
    sys.exit(main())
