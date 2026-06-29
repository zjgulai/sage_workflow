"""
SkillRunner — 真实脚本执行引擎 (Real Execution Engine)

通过 importlib 动态加载 skills/*/scripts/core.py 模块并调用其核心函数，
实现工作流中的 Job 真实执行。

执行策略:
- 优先: importlib 加载 core.py, 调用 process() 或 run() 函数
- 降级: importlib 加载 run.py, 调用 main()
- 兜底: 标记为 pending

用法:
    runner = SkillRunner()
    result = runner.execute("ecom-csv-processor", {"file_path": "/tmp/data.csv"})
"""

from __future__ import annotations

import importlib.util
import sys
import time
import traceback
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional, Callable

@dataclass
class ExecutionResult:
    """一次 Skill 脚本执行的结果。"""
    skill_name: str
    status: str          # 'completed' | 'failed' | 'skipped' | 'pending'
    exit_code: int = 0
    output: dict = field(default_factory=dict)
    error: str = ""
    duration_ms: float = 0.0
    source_module: str = ""

    def to_dict(self) -> dict:
        return {
            "skill_name": self.skill_name,
            "status": self.status,
            "output": self.output,
            "error": self.error,
            "duration_ms": round(self.duration_ms, 1),
            "source_module": self.source_module,
        }


class SkillRunner:
    """
    真实的 Skill 脚本执行器。

    执行流程:
    1. 根据 skill_name 定位 skills/{name}/scripts/ 目录
    2. 查找 core.py → 动态导入模块
    3. 查找核心函数 (process / run / main / generate_xxx)
    4. 调用函数，传入 input_data
    5. 返回 ExecutionResult
    """

    # 核心函数发现顺序 (按优先级)
    DISPATCH_FUNCTIONS = [
        "process",           # process(data) -> dict
        "run_pipeline",      # custom names
        "run",               # run(data) -> dict
        "main",              # main() -> dict
    ]

    def __init__(self, skills_root: str = None):
        if skills_root:
            self._skills_root = Path(skills_root)
        else:
            backend_dir = Path(__file__).resolve().parent.parent
            repo_root = backend_dir.parent.parent
            self._skills_root = repo_root.parent / "skills"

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
        """动态加载 Python 模块。"""
        self._ensure_path()
        try:
            spec = importlib.util.spec_from_file_location(module_name, module_path)
            if spec is None or spec.loader is None:
                return None
            module = importlib.util.module_from_spec(spec)
            sys.modules[module_name] = module
            spec.loader.exec_module(module)
            return module
        except Exception:
            return None

    def _find_dispatch_fn(self, module, input_data: dict = None) -> Optional[Callable]:
        """在模块中查找可调度的函数，按优先级匹配。"""
        input_data = input_data or {}
        import inspect

        # 1. Named dispatch functions: process, run_pipeline, run, main
        for name in self.DISPATCH_FUNCTIONS:
            fn = getattr(module, name, None)
            if callable(fn):
                return fn

        # 2. Single-parameter functions (safest — just pass input_data)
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
                # Scoring: prioritize single-param > high-overlap > low-required
                pref_score = (
                    100 if len(params) == 1 else  # single-param = best
                    overlap * 10 - required_count   # more overlap, fewer required
                )
                candidate = (pref_score, overlap, -required_count, len(params), name, obj)
                if len(params) == 1:
                    single_param_candidates.append(candidate)
                else:
                    multi_param_candidates.append(candidate)
            except (ValueError, TypeError):
                continue

        # Single-param functions are always safe — prefer them
        if single_param_candidates:
            single_param_candidates.sort(key=lambda x: -x[0])
            return single_param_candidates[0][5]

        # Multi-param: prefer highest overlap, lowest required args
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
    ) -> ExecutionResult:
        """
        执行一个 Skill 的脚本。

        Args:
            skill_name: Skill 名称
            input_data: 输入数据字典
            timeout_seconds: (保留参数, importlib 模式不需要)

        Returns:
            ExecutionResult
        """
        input_data = input_data or {}
        t0 = time.time()

        # Step 1: 查找 Skill 目录
        skill_dir = self._find_skill_dir(skill_name)
        if not skill_dir:
            return ExecutionResult(
                skill_name=skill_name,
                status="skipped",
                error=f"Skill directory not found: {skill_name}/scripts/",
                duration_ms=(time.time() - t0) * 1000,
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
            )

        # Step 3: 查找调度函数
        fn = self._find_dispatch_fn(module, input_data)
        if fn is None:
            return ExecutionResult(
                skill_name=skill_name,
                status="pending",
                error=f"No dispatch function found in module",
                duration_ms=(time.time() - t0) * 1000,
                source_module=source,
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

            # Build call kwargs: match input_data keys to function param names
            call_kwargs = {}
            for param_name in params:
                if param_name in input_data:
                    call_kwargs[param_name] = input_data[param_name]
                elif param_name in defaults:
                    call_kwargs[param_name] = defaults[param_name]

            # If no direct param match, pass input_data as first positional arg
            if not call_kwargs and params:
                first = params[0]
                call_kwargs = {first: input_data}
                # Fill remaining with defaults
                for pn in params[1:]:
                    if pn in defaults:
                        call_kwargs[pn] = defaults[pn]

            if not call_kwargs:
                result = fn()
            else:
                result = fn(**call_kwargs)

        except Exception as e:
            duration = (time.time() - t0) * 1000
            return ExecutionResult(
                skill_name=skill_name,
                status="failed",
                error=f"{type(e).__name__}: {str(e)[:500]}\n{traceback.format_exc()[-200:]}",
                duration_ms=duration,
                source_module=source,
            )

        duration = (time.time() - t0) * 1000

        # Step 5: 格式化输出
        output = self._normalize_output(result)

        return ExecutionResult(
            skill_name=skill_name,
            status="completed",
            output=output,
            duration_ms=duration,
            source_module=source,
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

    def execute_chain(
        self,
        skill_names: list[str],
        input_data: dict = None,
        timeout_seconds: float = 60.0,
    ) -> list[ExecutionResult]:
        """
        按顺序执行一组 Skill (链式执行)。
        每个 Skill 的输出会作为下一个的输入。
        """
        results = []
        current_input = input_data or {}

        for name in skill_names:
            result = self.execute(name, current_input, timeout_seconds)
            results.append(result)

            if result.status == "completed" and result.output:
                current_input = {
                    **current_input,
                    "_previous_skill": name,
                    "_previous_output": result.output,
                }

        return results


# ── 单例 ────────────────────────────────────────────────────────

_runner_instance: Optional[SkillRunner] = None

def get_runner() -> SkillRunner:
    global _runner_instance
    if _runner_instance is None:
        _runner_instance = SkillRunner()
    return _runner_instance
