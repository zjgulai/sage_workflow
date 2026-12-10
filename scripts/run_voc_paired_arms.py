#!/usr/bin/env python3
"""VOC paired arms executor: no_skill vs single_skill, same model/input, blind-review-ready.

Design source: layout/benchmarks/voc-execution-quality-review.yaml (frozen manifest)
Authorization:  layout/benchmarks/voc-paired-arms-authorization-20261211.yaml
Real case:      voc-real-execution-001 (digest-locked benchmark query)
Synthetic:      layout/benchmarks/voc-paired-arms-synthetic-cases-20261211.yaml

Outputs: eval/runs/voc-paired/<case_id>/<arm>.json + blind packet + sealed A/B mapping.
Budget:  hard stop at USD 20 (authorization cap).
"""
from __future__ import annotations

import hashlib
import json
import random
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

import yaml

REPO = Path(__file__).resolve().parent.parent
OUT_DIR = REPO / "eval" / "runs" / "voc-paired"
MODEL = "vod/gpt-6-astra[1m]"
BASE_URL = "http://127.0.0.1:3425"
BUDGET_CAP_USD = 20.0
NO_SKILL_SYSTEM = "You are a general-purpose assistant."
USER_TEMPLATE = "Task:\n{task_instruction}\n\nInput:\n{query}"


def claude_call(prompt: str, timeout_seconds: int = 600) -> dict:
    cmd = [
        "claude", "-p", "--bare", "--output-format", "json",
        "--no-session-persistence", "--permission-prompts", "none",
        "--effort", "medium", "--model", MODEL,
        "--settings", json.dumps({"env": {"ANTHROPIC_BASE_URL": BASE_URL}}, separators=(",", ":")),
    ]
    proc = subprocess.run(cmd, input=prompt, text=True, capture_output=True, timeout=timeout_seconds)
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError:
        payload = {"raw_stdout": proc.stdout[:2000], "stderr": proc.stderr[:1000], "error": "unparseable"}
    payload["_returncode"] = proc.returncode
    return payload


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode()).hexdigest()


def load_cases() -> list[dict]:
    review = yaml.safe_load((REPO / "layout/benchmarks/voc-execution-quality-review.yaml").read_text())
    bench = yaml.safe_load((REPO / "layout/benchmarks/skill-discovery-benchmark.yaml").read_text())

    def find_case(obj, target):
        if isinstance(obj, dict):
            if obj.get("id") == target:
                return obj
            for v in obj.values():
                r = find_case(v, target)
                if r:
                    return r
        elif isinstance(obj, list):
            for v in obj:
                r = find_case(v, target)
                if r:
                    return r
        return None

    cases = []
    real = review["cases"][0]
    bench_case = find_case(bench, real["source"]["case_id"])
    query = bench_case["query"]
    assert sha256_text(query) == real["source"]["query_sha256"], "real case digest mismatch — abort"
    cases.append({
        "id": real["id"], "skill": real["skill"], "grade": "real-reviewed",
        "task_instruction": real["task_instruction"], "input": query,
        "skill_md_sha256_expected": real.get("skill_md_sha256"),
    })
    syn = yaml.safe_load((REPO / "layout/benchmarks/voc-paired-arms-synthetic-cases-20261211.yaml").read_text())
    for c in syn["cases"]:
        cases.append({
            "id": c["id"], "skill": c["skill"], "grade": "synthetic",
            "task_instruction": c["task_instruction"], "input": c["input"],
            "skill_md_sha256_expected": None,
        })
    return cases


def solve_one(case: dict, arm: str) -> dict:
    skill_md = (REPO / "skills" / case["skill"] / "SKILL.md").read_text()
    if case.get("skill_md_sha256_expected"):
        actual = sha256_text(skill_md)
        if actual != case["skill_md_sha256_expected"]:
            print(f"WARN {case['id']}: SKILL.md digest drifted ({actual[:12]} vs locked {case['skill_md_sha256_expected'][:12]})")
    user = USER_TEMPLATE.format(task_instruction=case["task_instruction"], query=case["input"])
    prompt = (NO_SKILL_SYSTEM + "\n\n" + user) if arm == "no_skill" else (skill_md + "\n\n" + user)
    result = claude_call(prompt)
    out_text = result.get("result") or result.get("result_text") or ""
    record = {
        "case_id": case["id"], "skill": case["skill"], "arm": arm, "grade": case["grade"],
        "model": MODEL, "executed_at": datetime.now(timezone.utc).isoformat(),
        "output_text": out_text, "output_sha256": sha256_text(out_text),
        "cost_usd": (result.get("usage") or {}).get("total_cost_usd") or (result.get("total_cost_usd")),
        "is_error": result.get("is_error"), "returncode": result.get("_returncode"),
        "valid_json_output": bool(_try_json(out_text)),
    }
    return record


def _try_json(text: str):
    text = text.strip()
    if text.startswith("```"):
        text = text.strip("`").split("\n", 1)[-1] if "\n" in text else text
    try:
        return json.loads(text)
    except Exception:
        start = text.find("{")
        if start >= 0:
            try:
                return json.loads(text[start:])
            except Exception:
                return None
    return None


def main() -> int:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    cases = load_cases()
    only = sys.argv[1] if len(sys.argv) > 1 else None
    total_cost = 0.0
    rng = random.Random(20261211)
    mapping = {}
    for case in cases:
        if only and case["id"] != only:
            continue
        case_dir = OUT_DIR / case["id"]
        case_dir.mkdir(exist_ok=True)
        for arm in ("no_skill", "single_skill"):
            out_file = case_dir / f"{arm}.json"
            if out_file.exists():
                rec = json.loads(out_file.read_text())
                print(f"skip {case['id']}/{arm} (exists, cost=${rec.get('cost_usd')})")
                total_cost += rec.get("cost_usd") or 0
                continue
            if total_cost >= BUDGET_CAP_USD:
                print(f"BUDGET CAP reached ({total_cost:.2f}) — stopping")
                return 2
            print(f"run {case['id']}/{arm} ...", flush=True)
            rec = solve_one(case, arm)
            out_file.write_text(json.dumps(rec, ensure_ascii=False, indent=1))
            total_cost += rec.get("cost_usd") or 0
            print(f"  done len={len(rec['output_text'])} cost=${rec.get('cost_usd')} json={rec['valid_json_output']}")
        # sealed A/B assignment: coin flip whether A=no_skill
        a_is_no_skill = bool(rng.getrandbits(1))
        mapping[case["id"]] = {"A": "no_skill" if a_is_no_skill else "single_skill",
                               "B": "single_skill" if a_is_no_skill else "no_skill"}
    (OUT_DIR / "_sealed_ab_mapping.json").write_text(json.dumps(mapping, indent=1))
    print(f"total_cost=${total_cost:.4f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
