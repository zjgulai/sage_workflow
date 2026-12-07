"""Shared S5 executable-skill contract harness.

The harness validates declarations, positive/negative input gates, authorization
ordering, schema-validator compatibility, and the network-blocking test guard for
 every production skill exposing scripts/core.py or scripts/run.py.
"""
from __future__ import annotations

import importlib.util
import subprocess
import sys
from functools import lru_cache
from pathlib import Path
from typing import Any
import yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
BACKEND_ROOT = REPO_ROOT / "src" / "backend"
if str(BACKEND_ROOT) not in sys.path:
    sys.path.insert(0, str(BACKEND_ROOT))
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

def _load_skill_runner_class():
    spec = importlib.util.spec_from_file_location(
        "_s5_skill_runner", BACKEND_ROOT / "app" / "services" / "skill_runner.py"
    )
    if spec is None or spec.loader is None:
        raise RuntimeError("cannot load skill_runner.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    try:
        spec.loader.exec_module(module)
    finally:
        sys.modules.pop(spec.name, None)
    return module.SkillRunner


SkillRunner = _load_skill_runner_class()
from skills._shared.json_schema_validator import validate_json_schema  # noqa: E402

PILOT_VALID_INPUTS: dict[str, dict[str, Any]] = {
    "cbec-customer-voice-analyzer": {
        "feedback": [{"text": "battery is excellent", "rating": 5, "brand": "fixture"}]
    },
    "da-voc-sentiment-analyzer": {
        "reviews": [
            {"text": "quality is good", "rating": 5},
            {"text": "shipping is slow", "rating": 2},
        ]
    },
    "da-social-sentiment-tracker": {
        "input": "fixture-input.csv",
        "output": "fixture-output.csv",
        "format": "brandwatch",
    },
    "voc-single-post-intelligence-mining": {"input": "fixture post text"},
}


def repo_root() -> Path:
    return REPO_ROOT


@lru_cache(maxsize=1)
def registry() -> dict[str, Any]:
    return yaml.safe_load((REPO_ROOT / "layout" / "skill_runtime_registry.yaml").read_text(encoding="utf-8")) or {}


@lru_cache(maxsize=1)
def skill_runner() -> Any:
    return SkillRunner(skills_root=str(REPO_ROOT / "skills"))


def executable_skill_names() -> list[str]:
    skills = registry().get("skills") or {}
    return sorted(
        name
        for name, entry in skills.items()
        if isinstance(entry, dict)
        and isinstance(entry.get("runtime"), dict)
        and entry["runtime"].get("executable")
    )


def example_value(schema: dict[str, Any], key: str = "value") -> Any:
    if not isinstance(schema, dict):
        return "fixture"
    if "const" in schema:
        return schema["const"]
    enum = schema.get("enum")
    if isinstance(enum, list) and enum:
        return enum[0]
    schema_type = schema.get("type")
    if isinstance(schema_type, list):
        schema_type = next((item for item in schema_type if item != "null"), schema_type[0] if schema_type else None)
    if schema_type == "object" or (schema_type is None and isinstance(schema.get("properties"), dict)):
        required = schema.get("required") if isinstance(schema.get("required"), list) else []
        if not required:
            for union_key in ("anyOf", "oneOf"):
                options = schema.get(union_key)
                if isinstance(options, list) and options:
                    first = options[0] if isinstance(options[0], dict) else {}
                    first_required = first.get("required")
                    if isinstance(first_required, list):
                        required = first_required
                        break
        props = schema.get("properties") if isinstance(schema.get("properties"), dict) else {}
        return {str(prop): example_value(props.get(prop) or {}, str(prop)) for prop in required if prop in props}
    for union_key in ("oneOf", "anyOf"):
        options = schema.get(union_key)
        if isinstance(options, list) and options:
            return example_value(options[0], key)
    if schema_type == "array":
        item_schema = schema.get("items") if isinstance(schema.get("items"), dict) else {}
        count = schema.get("minItems") if isinstance(schema.get("minItems"), int) else 1
        return [example_value(item_schema, key) for _ in range(max(count, 1))]
    if schema_type == "integer":
        minimum = schema.get("minimum")
        return int(minimum) if isinstance(minimum, int) and minimum > 1 else 1
    if schema_type == "number":
        minimum = schema.get("minimum")
        return float(minimum) if isinstance(minimum, (int, float)) and minimum > 0 else 1.0
    if schema_type == "boolean":
        return True
    return f"fixture-{key}"


def positive_input(entry: dict[str, Any], skill_name: str) -> dict[str, Any]:
    if skill_name in PILOT_VALID_INPUTS:
        return dict(PILOT_VALID_INPUTS[skill_name])
    schema = ((entry.get("contract") or {}).get("input_schema")) or {}
    value = example_value(schema, skill_name)
    return value if isinstance(value, dict) else {"input": value}


def _policy_kwargs(entry: dict[str, Any], *, omit: str | None = None) -> dict[str, Any]:
    runtime = entry.get("runtime") or {}
    tools = set(runtime.get("allowed_tools") or [])
    effects = {effect for effect in (runtime.get("side_effects") or []) if effect != "none"}
    kwargs: dict[str, Any] = {
        "approval_granted": bool(runtime.get("approval_required")),
        "allow_network": runtime.get("network_access") != "denied",
        "granted_tools": tools,
        "allow_side_effects": effects,
    }
    if omit == "approval":
        kwargs["approval_granted"] = False
    elif omit == "network":
        kwargs["allow_network"] = False
    elif omit == "tool" and tools:
        kwargs["granted_tools"] = set(sorted(tools)[:-1])
    elif omit == "side_effect":
        kwargs["allow_side_effects"] = set()
    return kwargs


def network_import_guard(module_path: Path, module_name: str) -> str:
    """Import the exact entrypoint in an isolated subprocess with network hard-blocked.

    The probe installs process-wide network blockers before module import, then uses
    SkillRunner's production loader so package-relative import behavior matches real
    enforced execution.  Any import-time provider initialization that attempts a real
    network call fails closed in the subprocess instead of touching the network.
    """
    del module_name  # the subprocess derives a deterministic module name
    backend_python = BACKEND_ROOT / ".venv" / "bin" / "python"
    python = str(backend_python) if backend_python.is_file() else sys.executable
    probe = r"""
import socket
import sys
import urllib.request
from pathlib import Path


def blocked(*_args, **_kwargs):
    raise AssertionError("real network call blocked by S5 contract test")


socket.create_connection = blocked
socket.socket.connect = blocked
urllib.request.urlopen = blocked
try:
    import requests
    requests.sessions.Session.request = blocked
except Exception:
    pass
try:
    import httpx
    httpx.Client.request = blocked
    httpx.AsyncClient.request = blocked
except Exception:
    pass

try:
    socket.create_connection(("127.0.0.1", 1), timeout=0.01)
except AssertionError:
    pass
else:
    raise AssertionError("network blocker canary did not fire")

repo_root = sys.argv[1]
backend_root = sys.argv[2]
module_path = Path(sys.argv[3])
module_name = sys.argv[4]
sys.path.insert(0, repo_root)
sys.path.insert(0, backend_root)
from app.services.skill_runner import SkillRunner

runner = SkillRunner(skills_root=str(Path(repo_root) / "skills"))
module = runner._load_module(module_path, module_name)
if module is None:
    raise AssertionError(f"entrypoint did not load through production SkillRunner: {module_path}")
print("dynamic_import_network_blocked")
"""
    proc = subprocess.run(
        [
            python,
            "-c",
            probe,
            str(REPO_ROOT),
            str(BACKEND_ROOT),
            str(module_path),
            f"_s5_contract_{module_path.parent.parent.name.replace('-', '_')}",
        ],
        capture_output=True,
        text=True,
        timeout=10,
    )
    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout).strip().splitlines()
        tail = detail[-1] if detail else "unknown subprocess failure"
        raise AssertionError(f"network-blocked import failed for {module_path}: {tail}")
    return "dynamic_import_network_blocked"


def assert_executable_skill_contract(skill_name: str) -> None:
    reg = registry().get("skills") or {}
    entry = reg.get(skill_name)
    assert isinstance(entry, dict), f"{skill_name}: missing registry entry"
    runtime = entry.get("runtime") or {}
    contract = entry.get("contract") or {}
    assert runtime.get("executable") is True, f"{skill_name}: not executable"
    assert contract.get("status") == "typed", f"{skill_name}: typed contract missing"
    input_schema = contract.get("input_schema")
    output_schema = contract.get("output_schema")
    assert isinstance(input_schema, dict) and isinstance(output_schema, dict)
    assert input_schema.get("required") or input_schema.get("anyOf") or input_schema.get("oneOf"), f"{skill_name}: input contract must be non-vacuous"

    sources = runtime.get("declaration_sources") or {}
    required_policy_fields = {"allowed_tools", "risk_level", "side_effects", "approval_required", "network_access"}
    assert required_policy_fields.issubset(sources), f"{skill_name}: incomplete runtime declaration sources"
    assert all(sources[field] != "default_fail_closed" for field in required_policy_fields)
    assert runtime.get("network_access") in {"denied", "restricted", "required"}
    assert runtime.get("risk_level") in {"low", "medium", "high"}

    valid_input = positive_input(entry, skill_name)
    assert validate_json_schema(valid_input, input_schema) == [], f"{skill_name}: generated positive input invalid"
    assert validate_json_schema({}, input_schema), f"{skill_name}: empty input must violate non-vacuous input schema"
    canonical_output = example_value(output_schema, skill_name)
    assert validate_json_schema(canonical_output, output_schema) == [], f"{skill_name}: output schema must be validator-compatible"

    runner = skill_runner()
    allowed, message, verdict = runner.validate_runtime_policy(skill_name, valid_input, **_policy_kwargs(entry))
    assert allowed, f"{skill_name}: legal input did not pass enforcement: {message} {verdict}"

    bad_allowed, _bad_message, bad_verdict = runner.validate_runtime_policy(skill_name, {}, **_policy_kwargs(entry))
    assert not bad_allowed and bad_verdict.get("reason") == "input_contract_violation"

    if runtime.get("approval_required"):
        denied, _msg, no_approval = runner.validate_runtime_policy(skill_name, valid_input, **_policy_kwargs(entry, omit="approval"))
        assert not denied and no_approval.get("reason") == "approval_missing"
    if runtime.get("network_access") != "denied":
        denied, _msg, no_network = runner.validate_runtime_policy(skill_name, valid_input, **_policy_kwargs(entry, omit="network"))
        assert not denied and no_network.get("reason") == "network_access_denied"
    if runtime.get("allowed_tools"):
        denied, _msg, missing_tool = runner.validate_runtime_policy(skill_name, valid_input, **_policy_kwargs(entry, omit="tool"))
        assert not denied and missing_tool.get("reason") == "unauthorized_tools"
    non_none_effects = [effect for effect in runtime.get("side_effects") or [] if effect != "none"]
    if non_none_effects:
        denied, _msg, missing_effect = runner.validate_runtime_policy(skill_name, valid_input, **_policy_kwargs(entry, omit="side_effect"))
        assert not denied and missing_effect.get("reason") == "unauthorized_side_effects"

    entrypoint = runtime.get("entrypoint")
    module_path = REPO_ROOT / "skills" / skill_name / str(entrypoint)
    assert module_path.is_file(), f"{skill_name}: missing entrypoint {entrypoint}"
    status = network_import_guard(module_path, f"_s5_contract_{skill_name.replace('-', '_')}")
    assert status == "dynamic_import_network_blocked"
