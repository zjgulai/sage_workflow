#!/usr/bin/env python3
"""Infer and enforce baseline S5 contracts for executable production skills.

The generator is deliberately deterministic.  It preserves the four hand-written
VOC pilot contracts and fills the remaining core.py/run.py entrypoints with a
conservative baseline: typed input/output envelopes plus explicit least-privilege
 runtime declarations inferred from static script evidence.
"""
from __future__ import annotations

import argparse
import ast
import json
import re
import sys
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parents[1]
PILOT_SKILLS = {
    "cbec-customer-voice-analyzer",
    "da-social-sentiment-tracker",
    "da-voc-sentiment-analyzer",
    "voc-single-post-intelligence-mining",
}


# Hand-audited executable envelopes for deterministic skills whose library modules
# expose several helper functions.  Without these overrides a purely lexical scan
# can mistake a helper for the canonical SkillRunner input envelope.
SCHEMA_OVERRIDES: dict[str, dict[str, Any]] = {
    "kee-anchor-based-text-splitter": {
        "type": "object",
        "additionalProperties": True,
        "required": ["params"],
        "properties": {
            "params": {
                "type": "object",
                "additionalProperties": True,
                "required": ["content", "anchors"],
                "properties": {
                    "content": {"type": "string", "minLength": 1},
                    "anchors": {"type": "array", "minItems": 1, "items": {"type": "object"}},
                    "threshold": {"type": "number"},
                },
            }
        },
    },
    "scm-supplier-evaluator": {
        "type": "object",
        "additionalProperties": True,
        "required": ["supplier"],
        "properties": {
            "supplier": {"type": "object", "additionalProperties": True},
            "weights": {"type": "object", "additionalProperties": True},
            "config": {"type": "object", "additionalProperties": True},
        },
    },
    "cross-border-product-selection": {
        "type": "object",
        "additionalProperties": True,
        "required": ["asin_list"],
        "properties": {
            "asin_list": {"type": "array", "minItems": 1, "items": {"type": "string", "minLength": 1}},
            "config": {"type": "object", "additionalProperties": True},
        },
    },
    "ecom-csv-processor": {
        "type": "object",
        "additionalProperties": True,
        "anyOf": [{"required": ["input_path"]}, {"required": ["file_path"]}],
        "properties": {
            "input_path": {"type": "string", "minLength": 1},
            "file_path": {"type": "string", "minLength": 1},
            "output_path": {"type": "string", "minLength": 1},
            "platform": {"type": "string", "minLength": 1},
            "field_map": {"type": "object", "additionalProperties": True},
            "encoding": {"type": "string", "minLength": 1},
            "dedup_key": {"type": "string", "minLength": 1},
            "remove_duplicates": {"type": "boolean"},
        },
    },
    "mkt-paid-ads": {
        "type": "object",
        "additionalProperties": True,
        "required": ["platform_data"],
        "properties": {
            "platform_data": {"type": "object", "additionalProperties": True},
            "total_budget": {"type": "number"},
            "target_roas": {"type": "number"},
            "config": {"type": "object", "additionalProperties": True},
        },
    },
}


def split_frontmatter(text: str) -> tuple[str, str]:
    match = re.match(r"^---\n(.*?)\n---\n?", text, re.DOTALL)
    if not match:
        raise ValueError("missing YAML frontmatter")
    return match.group(1), text[match.end() :]


def entrypoint_for(skill_dir: Path) -> Path | None:
    for name in ("core.py", "run.py"):
        path = skill_dir / "scripts" / name
        if path.is_file():
            return path
    return None


def executable_skills() -> list[tuple[str, Path]]:
    rows: list[tuple[str, Path]] = []
    for skill_dir in sorted((REPO_ROOT / "skills").iterdir()):
        if not skill_dir.is_dir() or skill_dir.name.startswith(("_", ".")):
            continue
        ep = entrypoint_for(skill_dir)
        if ep:
            rows.append((skill_dir.name, ep))
    return rows


def annotation_type(node: ast.AST | None) -> str | None:
    if node is None:
        return None
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        return node.attr
    if isinstance(node, ast.Subscript):
        return annotation_type(node.value)
    if isinstance(node, ast.Constant):
        return str(node.value)
    return None


def schema_type(param: str, anno: str | None) -> dict[str, Any]:
    low = param.lower()
    if anno in {"int"} or low in {"top_n", "min_reviews", "days", "count", "limit"}:
        return {"type": "integer"}
    if anno in {"float"} or low in {"threshold", "score", "budget", "roas", "ratio"} or low.endswith("_rate"):
        return {"type": "number"}
    if anno in {"bool"} or low.startswith(("is_", "include_", "verbose", "strict")):
        return {"type": "boolean"}
    if anno in {"dict", "Dict", "Mapping"} or low in {"config", "options", "supplier", "product", "payload", "input_data", "params"}:
        return {"type": "object", "additionalProperties": True}
    if anno in {"list", "List", "Sequence", "Iterable"} or low.endswith("_list") or low in {
        "items", "records", "reviews", "products", "suppliers", "data", "rows", "anchors", "asins"
    }:
        return {"type": "array", "items": {"type": "object"}}
    return {"type": "string", "minLength": 1}


def public_functions(path: Path) -> list[tuple[str, list[tuple[str, str | None, bool]]]]:
    try:
        tree = ast.parse(path.read_text(encoding="utf-8", errors="replace"))
    except (OSError, SyntaxError):
        return []
    rows: list[tuple[str, list[tuple[str, str | None, bool]]]] = []
    for node in tree.body:
        if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) or node.name.startswith("_"):
            continue
        args = list(node.args.posonlyargs) + list(node.args.args)
        if args and args[0].arg in {"self", "cls"}:
            args = args[1:]
        defaults = [None] * (len(args) - len(node.args.defaults)) + list(node.args.defaults)
        params: list[tuple[str, str | None, bool]] = []
        for arg, default in zip(args, defaults):
            required = default is None
            params.append((arg.arg, annotation_type(arg.annotation), required))
        rows.append((node.name, params))
    return rows


def infer_from_functions(path: Path) -> dict[str, list[tuple[str, str | None, bool]]]:
    funcs = public_functions(path)
    by_name = {name: params for name, params in funcs}
    for preferred in ("process", "run_pipeline", "run", "main"):
        if preferred in by_name and by_name[preferred]:
            return {"source": f"python:{preferred}", "params": by_name[preferred]}
    singles = sorted((name, params) for name, params in funcs if len(params) == 1)
    if singles:
        return {"source": f"python:{singles[0][0]}", "params": singles[0][1]}
    candidates = sorted(
        ((sum(1 for _p, _a, req in params if req), len(params), name, params) for name, params in funcs if params),
        key=lambda row: (row[0], row[1], row[2]),
    )
    if candidates:
        row = candidates[0]
        return {"source": f"python:{row[2]}", "params": row[3]}
    return {"source": "python:none", "params": []}


def infer_from_argparse(text: str) -> list[tuple[str, str | None, bool]]:
    params: list[tuple[str, str | None, bool]] = []
    for match in re.finditer(r"add_argument\((.*?)\)", text, re.DOTALL):
        block = match.group(1)
        long_names = re.findall(r"['\"](--[a-zA-Z0-9][a-zA-Z0-9-]*)['\"]", block)
        if not long_names:
            continue
        name = long_names[0][2:].replace("-", "_")
        required = "required=True" in block.replace(" ", "")
        anno = "bool" if "store_true" in block or "store_false" in block else None
        if "type=int" in block:
            anno = "int"
        elif "type=float" in block:
            anno = "float"
        elif "type=json" in block or "json.loads" in block:
            anno = "dict"
        params.append((name, anno, required))
    return params


def infer_input_schema(skill_dir: Path, entrypoint: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    override = SCHEMA_OVERRIDES.get(skill_dir.name)
    if override:
        schema = {
            "$schema": "https://json-schema.org/draft/2020-12/schema",
            **override,
        }
        return schema, {"source": "hand_audited_override", "params": []}
    core = skill_dir / "scripts" / "core.py"
    inference = infer_from_functions(core if core.is_file() else entrypoint)
    params = inference["params"]
    if not params:
        params = infer_from_argparse(entrypoint.read_text(encoding="utf-8", errors="replace"))
        inference["source"] = "argparse"
    properties: dict[str, Any] = {}
    required: list[str] = []
    for param, anno, is_required in params:
        if param in {"argv", "args", "parser"}:
            continue
        properties[param] = schema_type(param, anno)
        if is_required and param not in required:
            required.append(param)
    union_required: list[dict[str, list[str]]] | None = None
    if not required:
        path_aliases = [name for name in ("input_path", "file_path") if name in properties]
        if path_aliases:
            # File-backed processors commonly accept either alias while both flags
            # remain optional in the Python signature.  The contract must preserve
            # that either/or requirement instead of inventing an unrelated input key.
            union_required = [{"required": [name]} for name in path_aliases]
        else:
            # Keep the baseline non-vacuous even when a CLI has only optional flags.
            properties.setdefault("input", {"type": "string", "minLength": 1})
            required = ["input"]
    schema = {
        "$schema": "https://json-schema.org/draft/2020-12/schema",
        "type": "object",
        "additionalProperties": True,
        "properties": properties,
    }
    if union_required:
        schema["anyOf"] = union_required
    else:
        schema["required"] = required
    return schema, inference


def output_schema() -> dict[str, Any]:
    return {
        "$schema": "https://json-schema.org/draft/2020-12/schema",
        "type": "object",
        "additionalProperties": True,
        "description": "Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.",
        "properties": {
            "result": {},
            "report_text": {"type": "string"},
            "output_file": {"type": "string"},
        },
    }


def _has_direct_network_api(path: Path) -> bool:
    try:
        tree = ast.parse(path.read_text(encoding="utf-8", errors="replace"))
    except (OSError, SyntaxError):
        return False
    network_roots = {"requests", "httpx", "urllib", "socket", "aiohttp"}
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            if any(alias.name.split(".")[0] in network_roots for alias in node.names):
                return True
        elif isinstance(node, ast.ImportFrom):
            if (node.module or "").split(".")[0] in network_roots:
                return True
        elif isinstance(node, ast.Attribute):
            value = node.value
            if isinstance(value, ast.Name) and value.id in network_roots:
                return True
    return False


def infer_runtime_policy(skill_dir: Path) -> dict[str, Any]:
    script_paths = sorted((skill_dir / "scripts").glob("*.py"))
    text_parts: list[str] = []
    for path in script_paths:
        text_parts.append(path.read_text(encoding="utf-8", errors="replace"))
    text = "\n".join(text_parts)
    low = text.lower()
    uses_llm = any(marker in low for marker in ("openai", "anthropic", "llm_pipeline", "api_key", "prompttemplate"))
    uses_network = uses_llm or any(_has_direct_network_api(path) for path in script_paths) or any(
        marker in low for marker in ("fetch_twitter", "fetch_reddit")
    )
    writes_files = any(
        marker in text for marker in ("write_text(", ".write(", "to_csv(", "writerow", "--output", "output_path")
    )
    reads_files = any(marker in text for marker in ("read_text(", "open(", "load_csv", "--input", "file_path"))

    tools: list[str] = []
    effects: list[str] = []
    if reads_files:
        tools.append("filesystem.read")
    if writes_files:
        tools.append("filesystem.write")
        effects.append("local_file_write")
    if uses_network:
        tools.append("llm.openai-compatible" if uses_llm else "http.external-api")
        effects.append("external_provider_request" if uses_llm else "external_network_request")
    tools = sorted(dict.fromkeys(tools))
    effects = sorted(dict.fromkeys(effects))
    return {
        "allowed_tools": tools,
        "risk_level": "medium" if uses_network else "low",
        "side_effects": effects or ["none"],
        "approval_required": bool(uses_network or writes_files),
        "network_access": "restricted" if uses_network else "denied",
    }


def yaml_block(key: str, value: Any) -> str:
    dumped = yaml.safe_dump({key: value}, allow_unicode=True, sort_keys=False, width=140).rstrip()
    return dumped + "\n"


def strip_top_level_blocks(fm: str, keys: set[str]) -> str:
    lines = fm.splitlines()
    output: list[str] = []
    skipping = False
    for line in lines:
        top = re.match(r"^([A-Za-z_][A-Za-z0-9_-]*):(?:\s|$)", line)
        if top:
            skipping = top.group(1) in keys
        if not skipping:
            output.append(line)
    return "\n".join(output).strip()


def update_skill_md(path: Path, input_schema: dict[str, Any], out_schema: dict[str, Any], runtime: dict[str, Any]) -> None:
    text = path.read_text(encoding="utf-8")
    fm, body = split_frontmatter(text)
    fm = strip_top_level_blocks(fm, {"input_schema", "output_schema", "runtime"})
    addition = yaml_block("input_schema", input_schema) + yaml_block("output_schema", out_schema) + yaml_block("runtime", runtime)
    updated = f"---\n{fm.rstrip()}\n{addition}---\n{body}"
    path.write_text(updated, encoding="utf-8")


def test_file_content(skill_name: str) -> str:
    return f'''"""S5 declarative contract regression for {skill_name}."""
import unittest

from skills._shared.s5_contract_harness import assert_executable_skill_contract


class TestS5Contract(unittest.TestCase):
    def test_typed_policy_contract_and_network_guard(self) -> None:
        assert_executable_skill_contract("{skill_name}")


if __name__ == "__main__":
    unittest.main()
'''


def write_contract_test(skill_dir: Path, skill_name: str) -> None:
    tests = skill_dir / "tests"
    tests.mkdir(exist_ok=True)
    target = tests / "test_s5_contract.py"
    target.write_text(test_file_content(skill_name), encoding="utf-8")


def load_frontmatter(path: Path) -> dict[str, Any]:
    fm, _body = split_frontmatter(path.read_text(encoding="utf-8"))
    return yaml.safe_load(fm) or {}


def upgrade(write_tests: bool = True) -> dict[str, Any]:
    rows = executable_skills()
    updated: list[str] = []
    preserved: list[str] = []
    inference_report: dict[str, str] = {}
    for name, ep in rows:
        skill_dir = REPO_ROOT / "skills" / name
        fm = load_frontmatter(skill_dir / "SKILL.md")
        if name in PILOT_SKILLS:
            preserved.append(name)
        else:
            input_schema, inference = infer_input_schema(skill_dir, ep)
            update_skill_md(skill_dir / "SKILL.md", input_schema, output_schema(), infer_runtime_policy(skill_dir))
            updated.append(name)
            inference_report[name] = inference["source"]
        if write_tests:
            write_contract_test(skill_dir, name)
    return {"total_executable": len(rows), "updated": updated, "preserved": preserved, "inference": inference_report}


def check() -> tuple[list[str], dict[str, int]]:
    problems: list[str] = []
    rows = executable_skills()
    typed = policy = tests = 0
    for name, _ep in rows:
        skill_dir = REPO_ROOT / "skills" / name
        try:
            fm = load_frontmatter(skill_dir / "SKILL.md")
        except Exception as exc:
            problems.append(f"{name}: frontmatter unreadable: {exc}")
            continue
        inp = fm.get("input_schema")
        out = fm.get("output_schema")
        runtime = fm.get("runtime") or {}
        if not isinstance(inp, dict) or not isinstance(out, dict) or not (inp.get("required") or inp.get("anyOf") or inp.get("oneOf")):
            problems.append(f"{name}: typed schema missing/non-vacuous")
        else:
            typed += 1
        required_fields = {"allowed_tools", "risk_level", "side_effects", "approval_required", "network_access"}
        if not isinstance(runtime, dict) or not required_fields.issubset(runtime):
            problems.append(f"{name}: incomplete runtime policy")
        elif runtime.get("network_access") not in {"denied", "restricted", "required"} or runtime.get("risk_level") not in {"low", "medium", "high"}:
            problems.append(f"{name}: invalid runtime policy values")
        else:
            policy += 1
        if not (skill_dir / "tests" / "test_s5_contract.py").is_file():
            problems.append(f"{name}: missing test_s5_contract.py")
        else:
            tests += 1
    return problems, {"executable": len(rows), "typed": typed, "policy": policy, "tests": tests}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--write", action="store_true")
    parser.add_argument("--report", default="")
    args = parser.parse_args()
    if args.check:
        problems, stats = check()
        print("s5_contract_coverage " + " ".join(f"{k}={v}" for k, v in sorted(stats.items())))
        if problems:
            for problem in problems[:80]:
                print(f"ERROR {problem}")
            print(f"ERROR total={len(problems)}")
            return 1
        print("s5_contract_coverage_ok=true")
        return 0
    if not args.write:
        parser.error("use --write or --check")
    result = upgrade()
    if args.report:
        Path(args.report).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"s5_contract_upgrade total={result['total_executable']} updated={len(result['updated'])} preserved={len(result['preserved'])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
