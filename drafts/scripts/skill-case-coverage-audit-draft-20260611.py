from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path
from typing import Any


def load_catalog(root: Path) -> list[dict[str, str]]:
    catalog_path = root / "layout" / "skills_structure.csv"
    with catalog_path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


def inspect_skill(root: Path, row: dict[str, str]) -> dict[str, Any]:
    name = row["name"]
    skill_dir = root / "skills" / name
    tests_dir = skill_dir / "tests"
    examples_dir = skill_dir / "examples"
    case_dirs = sorted(
        p for p in (tests_dir / "cases").iterdir()
        if p.is_dir()
    ) if (tests_dir / "cases").exists() else []
    py_tests = sorted(tests_dir.rglob("test_*.py")) if tests_dir.exists() else []
    success_cases = sorted(
        p for p in examples_dir.glob("*success-case*stable.md")
    ) if examples_dir.exists() else []
    momcozy_output = tests_dir / "momcozy" / "scenario-output.md"

    if py_tests:
        coverage_level = "L3"
    elif case_dirs and success_cases:
        coverage_level = "L2"
    elif momcozy_output.exists():
        coverage_level = "L1"
    elif (skill_dir / "SKILL.md").exists():
        coverage_level = "L0"
    else:
        coverage_level = "missing"

    return {
        "name": name,
        "business_domain": row.get("business_domain", ""),
        "complexity": row.get("complexity", ""),
        "has_momcozy_output": momcozy_output.exists(),
        "case_count": len(case_dirs),
        "success_case_count": len(success_cases),
        "py_test_count": len(py_tests),
        "coverage_level": coverage_level,
        "needs_success_case": len(success_cases) == 0,
        "needs_case_test": len(case_dirs) == 0,
    }


def build_report(root: Path) -> dict[str, Any]:
    skills = [inspect_skill(root, row) for row in load_catalog(root)]
    return {
        "total_skills": len(skills),
        "with_momcozy_output": sum(item["has_momcozy_output"] for item in skills),
        "with_case_tests": sum(item["case_count"] > 0 for item in skills),
        "with_success_cases": sum(item["success_case_count"] > 0 for item in skills),
        "with_py_tests": sum(item["py_test_count"] > 0 for item in skills),
        "coverage_levels": {
            level: sum(item["coverage_level"] == level for item in skills)
            for level in ("L0", "L1", "L2", "L3", "missing")
        },
        "skills": skills,
    }


def print_markdown(report: dict[str, Any]) -> None:
    print("# Skill Case Coverage Audit")
    print()
    print(f"- Total skills: {report['total_skills']}")
    print(f"- With momcozy output: {report['with_momcozy_output']}")
    print(f"- With case tests: {report['with_case_tests']}")
    print(f"- With success cases: {report['with_success_cases']}")
    print(f"- With Python tests: {report['with_py_tests']}")
    print()
    print("| Skill | Level | Momcozy | Cases | Success Cases | Py Tests |")
    print("|---|---|---:|---:|---:|---:|")
    for item in report["skills"]:
        print(
            f"| `{item['name']}` | {item['coverage_level']} | "
            f"{int(item['has_momcozy_output'])} | {item['case_count']} | "
            f"{item['success_case_count']} | {item['py_test_count']} |"
        )


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    report = build_report(args.root.resolve())
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print_markdown(report)


if __name__ == "__main__":
    main()
