"""
SkillRunner — 真实脚本执行引擎 (Real Execution Engine)

通过 importlib 动态加载 skills/*/scripts/core.py 模块并调用其核心函数，
实现工作流中的 Job 真实执行，并支持基于 layout/skill_runtime_registry.yaml 的
Fail-Closed 运行时策略与 Typed Contract 门禁校验 (S5 Runtime Governance)。
"""

from __future__ import annotations

import hashlib
import importlib.util
import sys
import time
import traceback
import types
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional

import yaml


@dataclass
class ExecutionResult:
    """一次 Skill 脚本执行的结果。"""
    skill_name: str
    status: str          # 'completed' | 'failed' | 'unknown' | 'skipped' | 'pending' | 'blocked'
    exit_code: int = 0
    output: dict = field(default_factory=dict)
    error: str = ""
    duration_ms: float = 0.0
    source_module: str = ""
    policy_verdict: dict = field(default_factory=dict)
    error_code: str = ""

    def to_dict(self) -> dict:
        payload = {
            "skill_name": self.skill_name,
            "status": self.status,
            "output": self.output,
            "error": self.error,
            "duration_ms": round(self.duration_ms, 1),
            "source_module": self.source_module,
        }
        if self.policy_verdict:
            payload["policy_verdict"] = self.policy_verdict
        if self.error_code:
            payload["error_code"] = self.error_code
        return payload


class SkillRunner:
    """
    真实的 Skill 脚本执行器。

    执行流程:
    1. 根据 skill_name 定位 skills/{name}/scripts/ 目录
    1.2. (可选或自动) 校验 skill_runtime_registry.yaml 的 contract 与 runtime policy 门禁
    1.5. 执行静态 AST 安全审计 (skill_sandbox.audit_skill)
    2. 查找 core.py / run.py → 动态导入模块
    3. 查找核心函数 (process / run / main)
    4. 调用函数，传入 input_data
    5. 校验 output_schema (若已声明 typed contract) 并返回 ExecutionResult
    """

    DISPATCH_FUNCTIONS = [
        "process",
        "run_pipeline",
        "run",
        "main",
    ]

    REQUIRED_POLICY_FIELDS = (
        "allowed_tools",
        "risk_level",
        "side_effects",
        "approval_required",
        "network_access",
    )

    def __init__(self, skills_root: str = None, registry_path: str | Path | None = None):
        if skills_root:
            self._skills_root = Path(skills_root)
        else:
            backend_dir = Path(__file__).resolve().parent.parent
            repo_root = backend_dir.parent.parent
            self._skills_root = repo_root.parent / "skills"

        if registry_path:
            self._registry_path = Path(registry_path)
        else:
            project_root = (
                self._skills_root.parent
                if self._skills_root.name == "skills"
                else self._skills_root
            )
            self._registry_path = project_root / "layout" / "skill_runtime_registry.yaml"
        self._registry_cache: Optional[dict[str, Any]] = None

    # ── Runtime Registry 加载与 Fail-Closed 门禁 ─────────────────────

    def _load_runtime_registry(self) -> dict[str, Any]:
        if self._registry_cache is not None:
            return self._registry_cache
        if not self._registry_path.is_file():
            return {}
        try:
            loaded = yaml.safe_load(self._registry_path.read_text(encoding="utf-8")) or {}
        except (OSError, yaml.YAMLError):
            return {}
        if isinstance(loaded, dict):
            self._registry_cache = loaded
            return loaded
        return {}

    def _get_registry_entry(self, skill_name: str) -> Optional[dict[str, Any]]:
        registry = self._load_runtime_registry()
        skills = registry.get("skills")
        if not isinstance(skills, dict):
            return None
        entry = skills.get(skill_name)
        return entry if isinstance(entry, dict) else None

    @staticmethod
    def _has_complete_policy(entry: Optional[dict[str, Any]]) -> bool:
        if not isinstance(entry, dict):
            return False
        runtime = entry.get("runtime")
        if not isinstance(runtime, dict):
            return False
        sources = runtime.get("declaration_sources")
        if not isinstance(sources, dict):
            return False
        return all(
            field in sources and sources.get(field) != "default_fail_closed"
            for field in SkillRunner.REQUIRED_POLICY_FIELDS
        )

    def runtime_policy_grants(self, skill_names: list[str]) -> dict[str, Any]:
        """Project the exact declared least-privilege grants needed for a trusted orchestrated run.

        The workspace executor is the user-initiated orchestrator.  It grants only
        capabilities explicitly declared by each skill's Runtime Registry policy;
        SkillRunner still validates every skill against its own contract and policy.
        """
        tools: set[str] = set()
        effects: set[str] = set()
        approval_required = False
        network_required = False
        for skill_name in skill_names:
            entry = self._get_registry_entry(skill_name)
            runtime = (entry or {}).get("runtime") if isinstance((entry or {}).get("runtime"), dict) else {}
            tools.update(str(tool) for tool in runtime.get("allowed_tools") or [])
            effects.update(
                str(effect)
                for effect in runtime.get("side_effects") or []
                if effect != "none"
            )
            approval_required = approval_required or bool(runtime.get("approval_required"))
            network_required = network_required or runtime.get("network_access") in {"restricted", "required"}
        return {
            "approval_granted": approval_required,
            "granted_tools": tools,
            "allow_network": network_required,
            "allow_side_effects": effects,
        }

    def validate_runtime_policy(
        self,
        skill_name: str,
        input_data: dict,
        *,
        approval_granted: bool = False,
        granted_tools: Optional[set[str]] = None,
        allow_network: bool = False,
        allow_side_effects: Optional[set[str]] = None,
    ) -> tuple[bool, str, dict[str, Any]]:
        """
        Deterministically enforce Runtime Registry contract & policy gates before import/dispatch.
        Fail-closed on unknown skill, unclassified risk, unknown network/side-effects,
        missing approval, unauthorized tools, skill_sha256 drift, or input_schema violation.
        """
        entry = self._get_registry_entry(skill_name)
        if entry is None:
            return (
                False,
                f"Runtime Registry gate blocked: unknown skill '{skill_name}' not in skill_runtime_registry.yaml",
                {"gate": "skill_runtime_registry", "reason": "unknown_skill"},
            )

        if entry.get("status") != "active":
            return (
                False,
                f"Runtime Registry gate blocked: skill '{skill_name}' status is '{entry.get('status')}'",
                {"gate": "skill_runtime_registry", "reason": "inactive_skill"},
            )

        # Provenance & version/digest integrity check
        provenance = entry.get("provenance") if isinstance(entry.get("provenance"), dict) else {}
        expected_sha = provenance.get("skill_sha256")
        skill_md_path = self._skills_root / skill_name / "SKILL.md"
        if expected_sha and skill_md_path.is_file():
            actual_sha = hashlib.sha256(skill_md_path.read_bytes()).hexdigest()
            if actual_sha != expected_sha:
                return (
                    False,
                    f"Runtime Registry gate blocked: SKILL.md digest drift for '{skill_name}'",
                    {"gate": "provenance", "reason": "skill_sha256_drift"},
                )

        runtime = entry.get("runtime") if isinstance(entry.get("runtime"), dict) else {}
        declaration_sources = (
            runtime.get("declaration_sources")
            if isinstance(runtime.get("declaration_sources"), dict)
            else {}
        )

        for field_name in self.REQUIRED_POLICY_FIELDS:
            if declaration_sources.get(field_name) in (None, "default_fail_closed"):
                return (
                    False,
                    f"Runtime Registry gate blocked: '{skill_name}' policy '{field_name}' is default_fail_closed",
                    {"gate": field_name, "reason": "default_fail_closed"},
                )

        if not runtime.get("executable", False) or not runtime.get("entrypoint"):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' has no executable entrypoint",
                {"gate": "entrypoint", "reason": "not_executable"},
            )

        risk_level = runtime.get("risk_level")
        if risk_level in (None, "unclassified", "unknown"):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' risk_level is unclassified",
                {"gate": "risk_level", "reason": "risk_unclassified"},
            )

        side_effects = runtime.get("side_effects")
        if not isinstance(side_effects, list) or not side_effects or "unknown" in side_effects:
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' side_effects is unknown",
                {"gate": "side_effects", "reason": "side_effects_unknown"},
            )

        approval_required = runtime.get("approval_required")
        if not isinstance(approval_required, bool):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' approval_required is not explicitly declared",
                {"gate": "approval_required", "reason": "approval_unknown"},
            )
        if approval_required and not approval_granted:
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' requires explicit approval (approval_required=true)",
                {"gate": "approval_required", "reason": "approval_missing"},
            )

        network_access = runtime.get("network_access")
        if network_access in (None, "unknown"):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' network_access is unknown",
                {"gate": "network_access", "reason": "network_unknown"},
            )
        if network_access != "denied" and not allow_network:
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' requires network_access='{network_access}'",
                {"gate": "network_access", "reason": "network_access_denied"},
            )

        allowed_tools = runtime.get("allowed_tools")
        if not isinstance(allowed_tools, list):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' allowed_tools must be a list",
                {"gate": "allowed_tools", "reason": "invalid_allowed_tools"},
            )
        if allowed_tools:
            permitted_tools = granted_tools if granted_tools is not None else set()
            unauthorized = sorted(set(allowed_tools) - permitted_tools)
            if unauthorized:
                return (
                    False,
                    f"Runtime Registry gate blocked: '{skill_name}' requests unauthorized tools {unauthorized}",
                    {"gate": "allowed_tools", "reason": "unauthorized_tools", "unauthorized_tools": unauthorized},
                )

        non_none_effects = [eff for eff in side_effects if eff != "none"]
        if non_none_effects:
            permitted_effects = allow_side_effects if allow_side_effects is not None else set()
            unapproved_effects = sorted(set(non_none_effects) - permitted_effects)
            if unapproved_effects:
                return (
                    False,
                    f"Runtime Registry gate blocked: '{skill_name}' side_effects {unapproved_effects} not authorized",
                    {"gate": "side_effects", "reason": "unauthorized_side_effects", "side_effects": unapproved_effects},
                )

        # Contract & input_schema validation
        contract = entry.get("contract") if isinstance(entry.get("contract"), dict) else {}
        if contract.get("status") != "typed" or not isinstance(contract.get("input_schema"), dict):
            return (
                False,
                f"Runtime Registry gate blocked: '{skill_name}' requires typed contract before enforced execution",
                {"gate": "contract", "reason": "typed_contract_missing"},
            )

        self._ensure_path()
        from skills._shared.json_schema_validator import (
            UnsupportedSchemaError,
            validate_json_schema,
        )

        try:
            issues = validate_json_schema(input_data, contract["input_schema"])
        except UnsupportedSchemaError as exc:
            return (
                False,
                f"Runtime Registry gate blocked: invalid input_schema for '{skill_name}': {exc}",
                {"gate": "input_schema", "reason": "unsupported_schema"},
            )
        if issues:
            return (
                False,
                f"Runtime Registry gate blocked: input_data violates input_schema for '{skill_name}': {'; '.join(issues[:3])}",
                {"gate": "input_schema", "reason": "input_contract_violation", "issues": issues},
            )

        return (
            True,
            "",
            {
                "gate": "passed",
                "risk_level": risk_level,
                "network_access": network_access,
                "approval_required": approval_required,
                "allowed_tools": list(allowed_tools),
                "side_effects": list(side_effects),
            },
        )

    # ── 入口查找 ────────────────────────────────────────────────────

    def _find_skill_dir(self, skill_name: str) -> Optional[Path]:
        p = self._skills_root / skill_name / "scripts"
        return p if p.is_dir() else None

    def _ensure_path(self):
        """确保项目根目录在 sys.path 中，使 skills._shared 等导入可用。"""
        project_root = str(self._skills_root.parent) if self._skills_root.name == "skills" else str(self._skills_root)
        if project_root not in sys.path:
            sys.path.insert(0, project_root)

    def _load_module(self, module_path: Path, module_name: str) -> Optional[object]:
        """动态加载 Python 模块，并为 scripts 包内相对导入提供确定性包上下文。"""
        self._ensure_path()
        try:
            package_name = f"{module_name}_scripts"
            package = sys.modules.get(package_name)
            if package is None:
                package = types.ModuleType(package_name)
                package.__path__ = [str(module_path.parent)]  # type: ignore[attr-defined]
                sys.modules[package_name] = package
            qualified_name = f"{package_name}.{module_path.stem}"
            spec = importlib.util.spec_from_file_location(qualified_name, module_path)
            if spec is None or spec.loader is None:
                return None
            module = importlib.util.module_from_spec(spec)
            sys.modules[qualified_name] = module
            spec.loader.exec_module(module)
            return module
        except Exception:
            return None

    def _find_dispatch_fn(self, module, input_data: dict = None) -> Optional[Callable]:
        """在模块中查找可调度的函数，按优先级匹配。"""
        input_data = input_data or {}
        import inspect

        for name in self.DISPATCH_FUNCTIONS:
            fn = getattr(module, name, None)
            if callable(fn):
                return fn

        single_param_candidates = []
        multi_param_candidates = []
        for name in sorted(dir(module)):
            if name.startswith("_"):
                continue
            obj = getattr(module, name, None)
            if not callable(obj) or isinstance(obj, type):
                continue
            try:
                sig = inspect.signature(obj)
                params = [p for p in sig.parameters.keys() if p not in ("self", "cls")]
                if not params:
                    continue
                required_count = sum(
                    1 for p in sig.parameters.values()
                    if p.name not in ("self", "cls") and p.default is inspect.Parameter.empty
                )
                overlap = len(set(params) & set(input_data.keys()))
                pref_score = (
                    100 if len(params) == 1 else
                    overlap * 10 - required_count
                )
                candidate = (pref_score, overlap, -required_count, len(params), name, obj)
                if len(params) == 1:
                    single_param_candidates.append(candidate)
                else:
                    multi_param_candidates.append(candidate)
            except (ValueError, TypeError):
                continue

        if single_param_candidates:
            single_param_candidates.sort(key=lambda x: -x[0])
            return single_param_candidates[0][5]

        if multi_param_candidates:
            multi_param_candidates.sort(key=lambda x: (-x[0], x[2]))
            return multi_param_candidates[0][5]

        return None

    # ── 执行核心 ────────────────────────────────────────────────────

    def execute(
        self,
        skill_name: str,
        input_data: dict = None,
        timeout_seconds: float = 60.0,
        *,
        enforce_registry: Optional[bool] = None,
        approval_granted: bool = False,
        granted_tools: Optional[set[str]] = None,
        allow_network: bool = False,
        allow_side_effects: Optional[set[str]] = None,
    ) -> ExecutionResult:
        """
        执行一个 Skill 的脚本。
        当 enforce_registry=True 或该 Skill 在 Runtime Registry 中已完成显式策略声明时，
        在模块导入与函数调度前强制执行 contract/policy 门禁。
        """
        input_data = input_data or {}
        t0 = time.time()

        entry = self._get_registry_entry(skill_name)
        should_enforce = (
            enforce_registry
            if enforce_registry is not None
            else self._has_complete_policy(entry)
        )

        policy_verdict: dict[str, Any] = {}
        if should_enforce:
            allowed, err_msg, policy_verdict = self.validate_runtime_policy(
                skill_name,
                input_data,
                approval_granted=approval_granted,
                granted_tools=granted_tools,
                allow_network=allow_network,
                allow_side_effects=allow_side_effects,
            )
            if not allowed:
                return ExecutionResult(
                    skill_name=skill_name,
                    status="blocked",
                    error=err_msg,
                    duration_ms=(time.time() - t0) * 1000,
                    policy_verdict=policy_verdict,
                )

        # Step 1: 查找 Skill 目录
        skill_dir = self._find_skill_dir(skill_name)
        if not skill_dir:
            return ExecutionResult(
                skill_name=skill_name,
                status="skipped",
                error=f"Skill directory not found: {skill_name}/scripts/",
                duration_ms=(time.time() - t0) * 1000,
                policy_verdict=policy_verdict,
            )

        # Step 1.5: Security audit — block critical patterns before loading
        from app.services.skill_sandbox import audit_skill

        _audit = audit_skill(skill_name, skill_dir)
        if _audit.blocked:
            return ExecutionResult(
                skill_name=skill_name,
                status="blocked",
                error=f"Security audit failed: {len(_audit.findings)} critical issues found",
                duration_ms=(time.time() - t0) * 1000,
                policy_verdict=policy_verdict,
            )

        # Step 2: 尝试加载 core.py 或 run.py
        module = None
        source = ""
        for candidate in ["core.py", "run.py"]:
            candidate_path = skill_dir / candidate
            if candidate_path.exists():
                module_name = f"_skill_{skill_name.replace('-', '_')}_{candidate.replace('.py', '')}"
                module = self._load_module(candidate_path, module_name)
                if module:
                    source = str(candidate_path)
                    break

        if module is None:
            return ExecutionResult(
                skill_name=skill_name,
                status="pending",
                error=f"No loadable module found in {skill_dir}",
                duration_ms=(time.time() - t0) * 1000,
                policy_verdict=policy_verdict,
            )

        # Step 3: 查找调度函数
        fn = self._find_dispatch_fn(module, input_data)
        if fn is None:
            return ExecutionResult(
                skill_name=skill_name,
                status="pending",
                error="No dispatch function found in module",
                duration_ms=(time.time() - t0) * 1000,
                source_module=source,
                policy_verdict=policy_verdict,
            )

        # Step 4: 调用函数 — 智能参数匹配
        try:
            import inspect
            sig = inspect.signature(fn)
            params = [p for p in sig.parameters.keys() if p not in ("self", "cls")]
            defaults = {
                k: p.default
                for k, p in sig.parameters.items()
                if p.default is not inspect.Parameter.empty and p.default is not inspect.Signature.empty
            }

            call_kwargs = {}
            for param_name in params:
                if param_name in input_data:
                    call_kwargs[param_name] = input_data[param_name]
                elif param_name in defaults:
                    call_kwargs[param_name] = defaults[param_name]

            if not call_kwargs and params:
                first = params[0]
                call_kwargs = {first: input_data}
                for pn in params[1:]:
                    if pn in defaults:
                        call_kwargs[pn] = defaults[pn]

            def _invoke_target():
                return fn(**call_kwargs) if call_kwargs else fn()

            if timeout_seconds and timeout_seconds > 0:
                import concurrent.futures

                pool = concurrent.futures.ThreadPoolExecutor(max_workers=1)
                fut = pool.submit(_invoke_target)
                try:
                    result = fut.result(timeout=float(timeout_seconds))
                except concurrent.futures.TimeoutError:
                    pool.shutdown(wait=False, cancel_futures=True)
                    duration = (time.time() - t0) * 1000
                    # 超时属于结果未知（可能已产生副作用），不得改判为 failed/skipped
                    return ExecutionResult(
                        skill_name=skill_name,
                        status="unknown",
                        error=f"TimeoutError: skill '{skill_name}' exceeded {timeout_seconds}s execution budget",
                        duration_ms=duration,
                        source_module=source,
                        policy_verdict=policy_verdict,
                        error_code="operation-reconcile-required",
                    )
                finally:
                    pool.shutdown(wait=False)
            else:
                result = _invoke_target()

        except Exception as e:
            duration = (time.time() - t0) * 1000
            return ExecutionResult(
                skill_name=skill_name,
                status="failed",
                error=f"{type(e).__name__}: {str(e)[:500]}\n{traceback.format_exc()[-200:]}",
                duration_ms=duration,
                source_module=source,
                policy_verdict=policy_verdict,
            )

        duration = (time.time() - t0) * 1000

        # Step 5: 格式化输出 & 校验 output_schema (若启用了 Registry 门禁)
        output = self._normalize_output(result)

        if should_enforce and isinstance(entry, dict):
            contract = entry.get("contract") if isinstance(entry.get("contract"), dict) else {}
            output_schema = contract.get("output_schema")
            if isinstance(output_schema, dict):
                from skills._shared.json_schema_validator import (
                    UnsupportedSchemaError,
                    validate_json_schema,
                )

                try:
                    out_issues = validate_json_schema(output, output_schema)
                except UnsupportedSchemaError as exc:
                    return ExecutionResult(
                        skill_name=skill_name,
                        status="blocked",
                        error=f"Runtime Registry gate blocked: invalid output_schema for '{skill_name}': {exc}",
                        duration_ms=duration,
                        source_module=source,
                        policy_verdict={**policy_verdict, "gate": "output_schema", "reason": "unsupported_schema"},
                    )
                if out_issues:
                    return ExecutionResult(
                        skill_name=skill_name,
                        status="blocked",
                        error=f"Runtime Registry gate blocked: output violates output_schema for '{skill_name}': {'; '.join(out_issues[:3])}",
                        duration_ms=duration,
                        source_module=source,
                        policy_verdict={**policy_verdict, "gate": "output_schema", "reason": "output_contract_violation", "issues": out_issues},
                    )

        return ExecutionResult(
            skill_name=skill_name,
            status="completed",
            output=output,
            duration_ms=duration,
            source_module=source,
            policy_verdict=policy_verdict,
        )

    def _normalize_output(self, result) -> dict:
        """将函数返回值规范化为 dict。"""
        if result is None:
            return {"result": None}
        if isinstance(result, dict):
            return result
        if isinstance(result, (list, tuple)):
            return {"items": list(result), "count": len(result)}
        if isinstance(result, str):
            return {"result": result}
        if hasattr(result, "to_dict"):
            return result.to_dict()
        if hasattr(result, "__dict__"):
            return result.__dict__
        return {"result": str(result)[:1000]}

    # ── 批量执行 ────────────────────────────────────────────────────

    def _validate_typed_handoff(self, skill_name: str, handoff_output: dict) -> dict[str, Any] | None:
        """Validate previous step output against next skill's input_schema (fail-closed).

        Returns a policy_verdict-shaped rejection dict, or None when accepted.
        """
        entry = self._get_registry_entry(skill_name)
        if not isinstance(entry, dict):
            return None
        contract = entry.get("contract") if isinstance(entry.get("contract"), dict) else {}
        schema = contract.get("input_schema")
        if not isinstance(schema, dict):
            return None
        self._ensure_path()
        from skills._shared.json_schema_validator import UnsupportedSchemaError, validate_json_schema

        try:
            issues = validate_json_schema(handoff_output, schema)
        except UnsupportedSchemaError as exc:
            return {"gate": "typed_handoff", "reason": "unsupported_schema", "message": str(exc)[:300]}
        if issues:
            return {"gate": "typed_handoff", "reason": "input_contract_violation", "issues": issues[:5]}
        return None

    def execute_chain(
        self,
        skill_names: list[str],
        input_data: dict = None,
        timeout_seconds: float = 60.0,
        *,
        enforce_registry: Optional[bool] = None,
        approval_granted: bool = False,
        granted_tools: Optional[set[str]] = None,
        allow_network: bool = False,
        allow_side_effects: Optional[set[str]] = None,
    ) -> list[ExecutionResult]:
        """按顺序执行一组 Skill (链式执行)，步骤之间走 typed handoff。

        上一步 completed 的输出作为 handoff 传给下一步：在派发前用 fail-closed 的
        JSON Schema 子集校验（未知关键字/远程 $ref 即拒），不符则本步不派发并落 policy_verdict。
        """
        results: list[ExecutionResult] = []
        current_input: dict = dict(input_data or {})
        handoff: Optional[dict] = None
        handoff_from: Optional[str] = None

        for name in skill_names:
            if handoff is not None:
                rejection = self._validate_typed_handoff(name, handoff)
                if rejection is not None:
                    results.append(
                        ExecutionResult(
                            skill_name=name,
                            status="blocked",
                            error=(
                                f"Typed handoff blocked: output of '{handoff_from}' violates "
                                f"input_schema for '{name}' ({rejection.get('reason')})"
                            ),
                            policy_verdict={**rejection, "from_skill": handoff_from},
                        )
                    )
                    break
                current_input = {**current_input, "handoff": {"from_skill": handoff_from, "output": handoff}}

            result = self.execute(
                name,
                current_input,
                timeout_seconds,
                enforce_registry=enforce_registry,
                approval_granted=approval_granted,
                granted_tools=granted_tools,
                allow_network=allow_network,
                allow_side_effects=allow_side_effects,
            )
            results.append(result)

            if result.status == "completed" and result.output:
                handoff = result.output
                handoff_from = name
            else:
                handoff = None
                handoff_from = None

        return results


# ── 单例 ────────────────────────────────────────────────────────

_runner_instance: Optional[SkillRunner] = None


def get_runner() -> SkillRunner:
    global _runner_instance
    if _runner_instance is None:
        _runner_instance = SkillRunner()
    return _runner_instance
