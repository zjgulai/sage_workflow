#!/usr/bin/env python3
"""Run deterministic VOC execution fixtures and compile L2 reports.

The no-Skill baseline is an explicit pass-through control. It measures only
whether loading one Skill produces the declared structured contract and fixture
assertions. It is not a general-model, human, production, or business baseline.
"""

from __future__ import annotations

import argparse
import contextlib
import hashlib
import importlib.util
import io
import json
import sys
import tempfile
import types
from pathlib import Path
from typing import Any
from unittest import mock

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to evaluate VOC execution quality.\n")
    raise SystemExit(1)


DEFAULT_REPO_ROOT = Path(__file__).resolve().parents[2]
if str(DEFAULT_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(DEFAULT_REPO_ROOT))

from skills._shared.json_schema_validator import (  # noqa: E402
    UnsupportedSchemaError,
    validate_json_schema,
)


EVALUATOR_ID = "layout/evaluate-voc-execution-quality@1.0.0"
BENCHMARK_RELATIVE_PATH = Path(
    "layout/benchmarks/voc-execution-quality-fixtures.yaml"
)
PILOT_SKILLS = (
    "cbec-customer-voice-analyzer",
    "da-voc-sentiment-analyzer",
    "voc-single-post-intelligence-mining",
    "da-social-sentiment-tracker",
)
REPORT_SUFFIX = "-execution-evaluation-report.yaml"
ASSERTION_OPERATORS = {"equals", "min_items", "min_length"}


class ExecutionEvaluationError(ValueError):
    """Raised when fixture evidence is malformed or cannot be reproduced."""


def load_yaml(path: Path) -> dict[str, Any]:
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as exc:
        raise ExecutionEvaluationError(f"{path}: invalid YAML: {exc}") from exc
    if not isinstance(value, dict):
        raise ExecutionEvaluationError(f"{path}: top level must be an object")
    return value


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_frontmatter(skill_dir: Path) -> dict[str, Any]:
    content = (skill_dir / "SKILL.md").read_text(encoding="utf-8")
    parts = content.split("---", 2)
    if len(parts) < 3:
        raise ExecutionEvaluationError(f"{skill_dir}/SKILL.md: missing frontmatter")
    try:
        value = yaml.safe_load(parts[1]) or {}
    except yaml.YAMLError as exc:
        raise ExecutionEvaluationError(
            f"{skill_dir}/SKILL.md: invalid frontmatter: {exc}"
        ) from exc
    if not isinstance(value, dict):
        raise ExecutionEvaluationError(
            f"{skill_dir}/SKILL.md: frontmatter must be an object"
        )
    return value


def load_module(path: Path, module_name: str) -> types.ModuleType:
    spec = importlib.util.spec_from_file_location(module_name, path)
    if spec is None or spec.loader is None:
        raise ExecutionEvaluationError(f"cannot import fixture entrypoint: {path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def validate_benchmark(benchmark: dict[str, Any]) -> list[dict[str, Any]]:
    if benchmark.get("status") != "fixture_diagnostic":
        raise ExecutionEvaluationError("benchmark.status must be fixture_diagnostic")
    if benchmark.get("evidence_grade") != "L2-fixture-or-dry-run":
        raise ExecutionEvaluationError(
            "benchmark.evidence_grade must be L2-fixture-or-dry-run"
        )
    if benchmark.get("runtime_stage") != "candidate":
        raise ExecutionEvaluationError("benchmark.runtime_stage must stay candidate")
    evaluated_on = benchmark.get("evaluated_on")
    if not isinstance(evaluated_on, str) or not evaluated_on:
        raise ExecutionEvaluationError("benchmark.evaluated_on is required")
    baseline = benchmark.get("baseline")
    if not isinstance(baseline, dict) or baseline.get("id") != "no-skill-pass-through":
        raise ExecutionEvaluationError(
            "benchmark.baseline must explicitly use no-skill-pass-through"
        )
    cases = benchmark.get("cases")
    if not isinstance(cases, list) or len(cases) != len(PILOT_SKILLS):
        raise ExecutionEvaluationError("benchmark must contain one case per pilot Skill")

    validated: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    seen_skills: set[str] = set()
    for index, case in enumerate(cases):
        if not isinstance(case, dict):
            raise ExecutionEvaluationError(f"cases[{index}] must be an object")
        case_id = case.get("id")
        skill = case.get("skill")
        payload = case.get("input")
        assertions = case.get("assertions")
        if not isinstance(case_id, str) or not case_id or case_id in seen_ids:
            raise ExecutionEvaluationError(f"cases[{index}].id must be unique")
        if skill not in PILOT_SKILLS or skill in seen_skills:
            raise ExecutionEvaluationError(
                f"cases[{index}].skill must identify one unique pilot Skill"
            )
        if not isinstance(payload, dict):
            raise ExecutionEvaluationError(f"cases[{index}].input must be an object")
        if not isinstance(assertions, list) or not assertions:
            raise ExecutionEvaluationError(
                f"cases[{index}].assertions must be a non-empty array"
            )
        for assertion_index, assertion in enumerate(assertions):
            if not isinstance(assertion, dict):
                raise ExecutionEvaluationError(
                    f"cases[{index}].assertions[{assertion_index}] must be an object"
                )
            if not isinstance(assertion.get("path"), str) or not assertion["path"]:
                raise ExecutionEvaluationError(
                    f"cases[{index}].assertions[{assertion_index}].path is required"
                )
            if assertion.get("operator") not in ASSERTION_OPERATORS:
                raise ExecutionEvaluationError(
                    f"cases[{index}].assertions[{assertion_index}] has unknown operator"
                )
            if "value" not in assertion:
                raise ExecutionEvaluationError(
                    f"cases[{index}].assertions[{assertion_index}].value is required"
                )
        seen_ids.add(case_id)
        seen_skills.add(str(skill))
        validated.append(case)
    if seen_skills != set(PILOT_SKILLS):
        raise ExecutionEvaluationError("benchmark pilot Skill coverage is incomplete")
    return validated


def get_path(value: object, dotted_path: str) -> tuple[bool, object]:
    current = value
    for part in dotted_path.split("."):
        if isinstance(current, dict) and part in current:
            current = current[part]
            continue
        if isinstance(current, list) and part.isdigit():
            index = int(part)
            if 0 <= index < len(current):
                current = current[index]
                continue
        return False, None
    return True, current


def evaluate_assertions(
    output: object, assertions: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    for assertion in assertions:
        found, actual = get_path(output, str(assertion["path"]))
        operator = assertion["operator"]
        expected = assertion["value"]
        passed = False
        if found and operator == "equals":
            passed = actual == expected
        elif found and operator == "min_items":
            passed = (
                isinstance(actual, list)
                and isinstance(expected, int)
                and not isinstance(expected, bool)
                and len(actual) >= expected
            )
        elif found and operator == "min_length":
            passed = (
                isinstance(actual, str)
                and isinstance(expected, int)
                and not isinstance(expected, bool)
                and len(actual) >= expected
            )
        results.append(
            {
                "path": assertion["path"],
                "operator": operator,
                "passed": passed,
            }
        )
    return results


def required_field_coverage(output: object, schema: dict[str, Any]) -> float:
    required = schema.get("required")
    if not isinstance(required, list) or not required:
        return 1.0
    if not isinstance(output, dict):
        return 0.0
    return sum(field in output for field in required) / len(required)


def execute_cbec(repo_root: Path, payload: dict[str, Any]) -> dict[str, Any]:
    module = load_module(
        repo_root / "skills/cbec-customer-voice-analyzer/scripts/core.py",
        "voc_execution_cbec",
    )
    return module.process(payload)


def execute_da_voc(repo_root: Path, payload: dict[str, Any]) -> dict[str, Any]:
    module = load_module(
        repo_root / "skills/da-voc-sentiment-analyzer/scripts/core.py",
        "voc_execution_da_voc",
    )
    return module.process(payload)


def execute_single_post(
    repo_root: Path,
    payload: dict[str, Any],
    runner_fixture: dict[str, Any],
) -> dict[str, Any]:
    module = load_module(
        repo_root / "skills/voc-single-post-intelligence-mining/scripts/run.py",
        "voc_execution_single_post",
    )
    parsed_json = runner_fixture.get("parsed_json")
    if not isinstance(parsed_json, dict):
        raise ExecutionEvaluationError(
            "single-post runner_fixture.parsed_json must be an object"
        )

    class FixturePipeline:
        def __init__(self, **_kwargs: object) -> None:
            pass

        def run(self, _messages: list[dict[str, Any]], template: object) -> object:
            del template
            return types.SimpleNamespace(
                success=True,
                content="unused fixture content",
                parsed_json=parsed_json,
                error=None,
            )

    argv = [
        "run.py",
        "--input",
        str(payload["input"]),
        "--model",
        str(payload.get("model", "fixture-model")),
        "--format",
        str(payload.get("format", "json")),
    ]
    stdout = io.StringIO()
    with mock.patch.object(module, "LLMPipeline", FixturePipeline), mock.patch.object(
        sys, "argv", argv
    ), contextlib.redirect_stdout(stdout):
        module.main()
    output = json.loads(stdout.getvalue())
    if not isinstance(output, dict):
        raise ExecutionEvaluationError("single-post fixture output must be an object")
    return output


def execute_social(repo_root: Path, payload: dict[str, Any]) -> dict[str, Any]:
    module = load_module(
        repo_root / "skills/da-social-sentiment-tracker/scripts/run.py",
        "voc_execution_social",
    )
    with tempfile.TemporaryDirectory() as temp_dir:
        output_path = Path(temp_dir) / "social.csv"
        with mock.patch.object(
            module, "fetch_twitter", side_effect=AssertionError("network call")
        ), mock.patch.object(
            module, "fetch_reddit", side_effect=AssertionError("network call")
        ), contextlib.redirect_stdout(io.StringIO()):
            output = module.run_pipeline(
                input_file=payload.get("input"),
                output_file=str(output_path),
                source_format=payload.get("format"),
                platform=payload.get("platform"),
                query=payload.get("query"),
                subreddit=payload.get("subreddit"),
                days=payload.get("days", 7),
                verbose=payload.get("verbose", False),
            )
        if not output_path.is_file():
            raise ExecutionEvaluationError("social fixture did not write its temp artifact")
    if not isinstance(output, dict):
        raise ExecutionEvaluationError("social fixture output must be an object")
    output["output_file"] = "<temporary>/social.csv"
    return output


def execute_skill(
    repo_root: Path,
    case: dict[str, Any],
) -> dict[str, Any]:
    skill = case["skill"]
    payload = case["input"]
    if skill == "cbec-customer-voice-analyzer":
        return execute_cbec(repo_root, payload)
    if skill == "da-voc-sentiment-analyzer":
        return execute_da_voc(repo_root, payload)
    if skill == "voc-single-post-intelligence-mining":
        runner_fixture = case.get("runner_fixture")
        if not isinstance(runner_fixture, dict):
            raise ExecutionEvaluationError("single-post runner_fixture is required")
        return execute_single_post(repo_root, payload, runner_fixture)
    if skill == "da-social-sentiment-tracker":
        return execute_social(repo_root, payload)
    raise ExecutionEvaluationError(f"unsupported pilot Skill: {skill}")


def score_output(
    output: object,
    output_schema: dict[str, Any],
    assertions: list[dict[str, Any]],
) -> dict[str, Any]:
    schema_issues = validate_json_schema(output, output_schema)
    assertion_results = evaluate_assertions(output, assertions)
    assertions_passed = sum(result["passed"] is True for result in assertion_results)
    return {
        "schema_valid": not schema_issues,
        "schema_issue_count": len(schema_issues),
        "required_field_coverage": required_field_coverage(output, output_schema),
        "assertions_passed": assertions_passed,
        "assertions_total": len(assertion_results),
        "task_success": not schema_issues and assertions_passed == len(assertion_results),
        "assertions": assertion_results,
    }


def aggregate(scores: list[dict[str, Any]]) -> dict[str, float | int]:
    case_count = len(scores)
    if case_count == 0:
        return {
            "case_count": 0,
            "schema_valid_rate": 0.0,
            "task_success_rate": 0.0,
            "mean_required_field_coverage": 0.0,
        }
    return {
        "case_count": case_count,
        "schema_valid_rate": sum(score["schema_valid"] is True for score in scores)
        / case_count,
        "task_success_rate": sum(score["task_success"] is True for score in scores)
        / case_count,
        "mean_required_field_coverage": sum(
            float(score["required_field_coverage"]) for score in scores
        )
        / case_count,
    }


def evaluate_repository(repo_root: Path) -> dict[str, Any]:
    repo_root = repo_root.resolve()
    benchmark_path = repo_root / BENCHMARK_RELATIVE_PATH
    benchmark = load_yaml(benchmark_path)
    cases = validate_benchmark(benchmark)
    case_results: list[dict[str, Any]] = []
    field_validated_skills: list[str] = []

    for case in cases:
        skill = str(case["skill"])
        skill_dir = repo_root / "skills" / skill
        frontmatter = load_frontmatter(skill_dir)
        input_schema = frontmatter.get("input_schema")
        output_schema = frontmatter.get("output_schema")
        if not isinstance(input_schema, dict) or not isinstance(output_schema, dict):
            raise ExecutionEvaluationError(f"{skill}: typed contract is incomplete")
        try:
            input_issues = validate_json_schema(case["input"], input_schema)
        except UnsupportedSchemaError as exc:
            raise ExecutionEvaluationError(f"{skill}: unsupported input schema: {exc}") from exc
        if input_issues:
            raise ExecutionEvaluationError(
                f"{skill}: fixture input violates schema: {'; '.join(input_issues)}"
            )

        skill_output = execute_skill(repo_root, case)
        no_skill_output = {"raw_input": case["input"]}
        assertions = case["assertions"]
        try:
            no_skill_score = score_output(no_skill_output, output_schema, assertions)
            skill_score = score_output(skill_output, output_schema, assertions)
        except UnsupportedSchemaError as exc:
            raise ExecutionEvaluationError(
                f"{skill}: unsupported output schema: {exc}"
            ) from exc
        if skill_score["schema_valid"] is True:
            field_validated_skills.append(skill)
        case_results.append(
            {
                "id": case["id"],
                "skill": skill,
                "skill_version": str(frontmatter.get("version", "")),
                "skill_md_sha256": sha256_file(skill_dir / "SKILL.md"),
                "input_schema_valid": True,
                "no_skill": no_skill_score,
                "single_skill": skill_score,
            }
        )

    no_skill_scores = [result["no_skill"] for result in case_results]
    single_skill_scores = [result["single_skill"] for result in case_results]
    return {
        "schema_version": str(benchmark.get("schema_version", "")),
        "evaluator": EVALUATOR_ID,
        "evidence_grade": "L2-fixture-or-dry-run",
        "evaluated_on": benchmark["evaluated_on"],
        "pilot_workflow": benchmark.get("pilot_workflow"),
        "runtime_stage": "candidate",
        "benchmark": str(BENCHMARK_RELATIVE_PATH),
        "benchmark_sha256": sha256_file(benchmark_path),
        "evaluator_sha256": sha256_file(Path(__file__).resolve()),
        "validator_sha256": sha256_file(
            repo_root / "skills/_shared/json_schema_validator.py"
        ),
        "case_count": len(case_results),
        "network_calls": 0,
        "provider_calls": 0,
        "field_validated_skills": sorted(field_validated_skills),
        "no_skill": aggregate(no_skill_scores),
        "single_skill": aggregate(single_skill_scores),
        "cases": case_results,
        "supported_claim": "L2 structural contract and fixture assertion comparison only.",
        "forbidden_claims": [
            "real task-success improvement",
            "production quality",
            "business value",
        ],
    }


def build_report(result: dict[str, Any], case_result: dict[str, Any]) -> dict[str, Any]:
    skill = str(case_result["skill"])
    single = case_result["single_skill"]
    passed = single["task_success"] is True
    return {
        "report_kind": "execution_quality_fixture",
        "eval_info": {
            "skill_name": skill,
            "skill_path": f"skills/{skill}",
            "skill_version": case_result["skill_version"],
            "evaluated_on": result["evaluated_on"],
            "schema_version": result["schema_version"],
            "evaluator": result["evaluator"],
            "evidence_grade": result["evidence_grade"],
            "source_type": "repository_fixture",
            "benchmark": result["benchmark"],
            "benchmark_sha256": result["benchmark_sha256"],
            "evaluator_sha256": result["evaluator_sha256"],
            "validator_sha256": result["validator_sha256"],
            "skill_md_sha256": case_result["skill_md_sha256"],
        },
        "scope": {
            "supported_claim": result["supported_claim"],
            "forbidden_claims": result["forbidden_claims"],
        },
        "safety": {
            "network_calls": 0,
            "provider_calls": 0,
            "external_side_effects": False,
            "local_temp_files_only": True,
        },
        "comparison": {
            "case_id": case_result["id"],
            "input_schema_valid": case_result["input_schema_valid"],
            "no_skill": case_result["no_skill"],
            "single_skill": single,
        },
        "status": "fixture_pass" if passed else "fixture_fail",
        "recommendation": (
            "Keep Candidate-only; collect reviewed real-task evidence before promotion."
            if passed
            else "Repair the deterministic contract failure before further evaluation."
        ),
    }


def expected_reports(
    repo_root: Path, result: dict[str, Any] | None = None
) -> dict[Path, str]:
    if result is None:
        result = evaluate_repository(repo_root)
    reports: dict[Path, str] = {}
    for case_result in result["cases"]:
        skill = str(case_result["skill"])
        path = (
            repo_root
            / "skills"
            / skill
            / "eval-reports"
            / f"{skill}{REPORT_SUFFIX}"
        )
        reports[path] = yaml.safe_dump(
            build_report(result, case_result),
            allow_unicode=True,
            sort_keys=False,
        )
    return reports


def report_status(
    repo_root: Path, result: dict[str, Any] | None = None
) -> tuple[list[str], list[str]]:
    current_skills: list[str] = []
    mismatches: list[str] = []
    for path, expected in expected_reports(repo_root, result).items():
        if not path.is_file():
            mismatches.append(f"missing:{path.relative_to(repo_root)}")
        elif path.read_text(encoding="utf-8") != expected:
            mismatches.append(f"stale:{path.relative_to(repo_root)}")
        else:
            current_skills.append(path.parents[1].name)
    return sorted(current_skills), mismatches


def report_mismatches(repo_root: Path) -> list[str]:
    _current_skills, mismatches = report_status(repo_root)
    return mismatches


def write_reports(repo_root: Path) -> list[Path]:
    written: list[Path] = []
    for path, content in expected_reports(repo_root).items():
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")
        written.append(path)
    return written


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Evaluate deterministic VOC execution quality fixtures."
    )
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=DEFAULT_REPO_ROOT,
        help="Repository root (default: inferred from script path)",
    )
    action = parser.add_mutually_exclusive_group()
    action.add_argument("--check", action="store_true", help="Fail if reports are stale.")
    action.add_argument("--write", action="store_true", help="Regenerate reports.")
    args = parser.parse_args()
    try:
        if args.write:
            for path in write_reports(args.repo_root.resolve()):
                print(f"written={path}")
            return 0
        if args.check:
            repo_root = args.repo_root.resolve()
            result = evaluate_repository(repo_root)
            current_skills, mismatches = report_status(repo_root, result)
            for mismatch in mismatches:
                print(f"report_mismatch={mismatch}")
            if mismatches:
                return 1
            print(f"reports_current={len(current_skills)}")
            print(f"fixture_cases={result['case_count']}")
            print(f"single_skill_task_success_rate={result['single_skill']['task_success_rate']}")
            print(f"network_calls={result['network_calls']}")
            print(f"provider_calls={result['provider_calls']}")
            return 0
        result = evaluate_repository(args.repo_root)
    except (OSError, ExecutionEvaluationError) as exc:
        sys.stderr.write(f"execution_evaluation_error={exc}\n")
        return 1
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
