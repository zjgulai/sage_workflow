#!/usr/bin/env python3
"""Merge eval/routing-bench-parts/part-*.json into eval/routing-bench.json.

Fragment format (per part file):
  {"<skill>": {"positive": [q,...], "hard_negative": [{"query":..., "belongs_to":...}, ...]}}

Merged bench format:
  {"version":1, "generated_at":..., "cases":[{"query","expected","avoid"?,"kind"}]}

Validation: every case's expected/avoid must be a real skill in skills/;
every skill must have >=3 positive cases; duplicate queries rejected.
"""

from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

import yaml

REPO = Path(__file__).resolve().parent.parent
PARTS_DIR = REPO / "eval" / "routing-bench-parts"
OUT_PATH = REPO / "eval" / "routing-bench.json"
SKILLS_DIR = REPO / "skills"


def skill_names() -> set[str]:
    names = set()
    for d in SKILLS_DIR.iterdir():
        if not d.is_dir() or d.name in {"_shared"} or d.name.startswith("."):
            continue
        skill_md = d / "SKILL.md"
        if not skill_md.exists():
            continue
        try:
            text = skill_md.read_text(encoding="utf-8", errors="replace")
        except OSError:
            continue
        if not text.startswith("---"):
            names.add(d.name)
            continue
        end = text.find("\n---", 3)
        try:
            fm = yaml.safe_load(text[3:end]) if end != -1 else {}
        except yaml.YAMLError:
            fm = {}
        names.add(str((fm or {}).get("name") or d.name))
    return names


def main() -> int:
    valid = skill_names()
    parts = sorted(PARTS_DIR.glob("part-*.json"))
    if not parts:
        print(f"no part files in {PARTS_DIR}", file=sys.stderr)
        return 2

    cases: list[dict] = []
    pos_queries: dict[str, set[str]] = {}
    # key: (query, expected) — same query may legitimately appear twice when it
    # asserts the same target (e.g. positive + hard_negative belonging elsewhere).
    seen: dict[tuple[str, str], int] = {}
    query_expected: dict[str, str] = {}
    errors: list[str] = []

    def add_case(pname: str, query: str, expected: str, kind: str, avoid: str | None) -> None:
        if kind == "positive":
            pos_queries.setdefault(expected, set()).add(query)
        key = (query, expected)
        if key in seen:
            # keep the richer entry (one carrying `avoid`)
            if avoid and not cases[seen[key]].get("avoid"):
                cases[seen[key]]["avoid"] = avoid
                cases[seen[key]]["kind"] = "hard_negative"
            return
        if query in query_expected and query_expected[query] != expected:
            errors.append(
                f"{pname}: query asserts two different skills: "
                f"'{query[:40]}' -> {query_expected[query]} vs {expected}"
            )
            return
        query_expected[query] = expected
        seen[key] = len(cases)
        case = {"query": query, "expected": expected, "kind": kind}
        if avoid:
            case["avoid"] = avoid
        cases.append(case)

    for p in parts:
        try:
            frag = json.loads(p.read_text(encoding="utf-8"))
        except json.JSONDecodeError as e:
            errors.append(f"{p.name}: invalid JSON: {e}")
            continue
        for skill, entry in frag.items():
            if skill not in valid:
                errors.append(f"{p.name}: unknown skill '{skill}'")
                continue
            for q in entry.get("positive", []):
                q = str(q).strip()
                if q:
                    add_case(p.name, q, skill, "positive", None)
            for neg in entry.get("hard_negative", []):
                q = str(neg.get("query", "")).strip()
                belongs = str(neg.get("belongs_to", "")).strip()
                if not q or not belongs:
                    errors.append(f"{p.name}: malformed hard_negative under {skill}")
                    continue
                if belongs not in valid:
                    errors.append(f"{p.name}: hard_negative belongs_to '{belongs}' not a skill (under {skill})")
                    continue
                add_case(p.name, q, belongs, "hard_negative", skill)

    case_queries_by_expected: dict[str, set[str]] = {}
    for c in cases:
        case_queries_by_expected.setdefault(c["expected"], set()).add(c["query"])
    per_skill_pos = {
        s: len(pos_queries.get(s, set()) & case_queries_by_expected.get(s, set()))
        for s in valid
    }
    missing = sorted(s for s, n in per_skill_pos.items() if n == 0)
    thin = {s: n for s, n in per_skill_pos.items() if 0 < n < 3}
    if missing:
        errors.append(f"skills with no positive cases: {missing}")
    if thin:
        errors.append(f"skills with <3 positive cases: {thin}")
    if errors:
        print("VALIDATION FAILED:", file=sys.stderr)
        for e in errors:
            print(f"  - {e}", file=sys.stderr)
        return 1

    bench = {
        "version": 1,
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "generator": "scripts/build_routing_bench.py",
        "n_skills": len(valid),
        "cases": cases,
    }
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(json.dumps(bench, ensure_ascii=False, indent=2), encoding="utf-8")
    n_pos = sum(1 for c in cases if c["kind"] == "positive")
    n_neg = len(cases) - n_pos
    print(f"merged {len(parts)} parts -> {OUT_PATH.relative_to(REPO)}")
    print(f"cases: {len(cases)} total ({n_pos} positive + {n_neg} hard_negative), skills covered: {len(per_skill_pos)}/{len(valid)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
