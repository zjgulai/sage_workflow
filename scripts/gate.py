#!/usr/bin/env python3
"""Single-command fail-closed verification gate for lute_skills_starlink.

Runs syntax compilation, Registry/Graph/VOC governance checks, lexical routing
regression gate, generated workflow skills plus Sanbao contract-snapshot and
market compiler invariants (when present), contract tests, backend pytest, and
optional full-stack Pyright + Next.js build checks.
"""

from __future__ import annotations

import argparse
import os
import py_compile
import shutil
import subprocess
import sys
import time
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent


def _backend_python() -> str:
    venv_py = REPO_ROOT / "src" / "backend" / ".venv" / "bin" / "python"
    if venv_py.is_file() and os.access(venv_py, os.X_OK):
        return str(venv_py)
    return sys.executable


def _compile_all_python() -> tuple[bool, str]:
    roots = ("skills", "src/backend/app", "src/backend/tests", "scripts", "layout/scripts")
    errors: list[str] = []
    checked = 0
    for rel in roots:
        base = REPO_ROOT / rel
        if not base.exists():
            continue
        for py in sorted(base.rglob("*.py")):
            if "__pycache__" in py.parts or ".venv" in py.parts:
                continue
            checked += 1
            try:
                py_compile.compile(str(py), doraise=True)
            except py_compile.PyCompileError as exc:
                errors.append(f"{py.relative_to(REPO_ROOT)}: {exc}")
    if errors:
        return False, "\n".join(errors[:20])
    return True, f"compiled {checked} Python files"


def _run_step(
    name: str,
    argv: list[str],
    *,
    cwd: Path = REPO_ROOT,
    env_extra: dict[str, str] | None = None,
) -> tuple[bool, float, str]:
    t0 = time.monotonic()
    env = os.environ.copy()
    if env_extra:
        env.update(env_extra)
    proc = subprocess.run(
        argv,
        cwd=str(cwd),
        env=env,
        capture_output=True,
        text=True,
    )
    elapsed = time.monotonic() - t0
    out = (proc.stdout + "\n" + proc.stderr).strip()
    return proc.returncode == 0, elapsed, out


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--full",
        action="store_true",
        help="Also run Pyright and Next.js TypeScript + production build gates",
    )
    args = parser.parse_args()

    py = sys.executable
    backend_py = _backend_python()
    tmp_dir = REPO_ROOT / "tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    ok_syntax, syntax_msg = _compile_all_python()
    print(f"[{'PASS' if ok_syntax else 'FAIL'}] python-syntax ({syntax_msg})")
    if not ok_syntax:
        return 1

    steps: list[tuple[str, list[str], Path, dict[str, str] | None]] = [
        ("sync-skills-dry-run", [py, "scripts/sync_skills.py", "--dry-run"], REPO_ROOT / "layout", None),
        ("sync-master-index-dry-run", [py, "scripts/sync_master_index.py", "--dry-run"], REPO_ROOT / "layout", None),
        ("sync-graph-maps-check", [py, "scripts/sync_graph_runtime_maps.py", "--check"], REPO_ROOT / "layout", None),
        ("sync-runtime-registry-check", [py, "scripts/sync_runtime_registry.py", "--check"], REPO_ROOT / "layout", None),
        ("validate-graph-consistency", [py, "scripts/validate_graph_consistency.py"], REPO_ROOT / "layout", None),
        ("evaluate-skill-discovery", [py, "scripts/evaluate_skill_discovery.py", "--validate"], REPO_ROOT / "layout", None),
        (
            "evaluate-voc-discovery-fixtures",
            [
                py,
                "scripts/evaluate_skill_discovery.py",
                "--benchmark",
                "layout/benchmarks/voc-comment-analysis-fixtures.yaml",
                "--validate",
            ],
            REPO_ROOT / "layout",
            None,
        ),
        ("evaluate-voc-execution-quality", [py, "scripts/evaluate_voc_execution_quality.py", "--check"], REPO_ROOT / "layout", None),
        ("validate-voc-execution-review", [py, "scripts/validate_voc_execution_review.py", "--check"], REPO_ROOT / "layout", None),
        ("evaluate-skill-graph-s0", [py, "scripts/evaluate_skill_graph_scales.py", "--require-s0"], REPO_ROOT / "layout", None),
        (
            "route-bench-lexical-gate",
            [
                py,
                "scripts/route_bench.py",
                "--tier",
                "lexical",
                "--gate",
                "--threshold",
                "0.94",
                "--out",
                str(tmp_dir / "gate-route-bench.json"),
            ],
            REPO_ROOT,
            None,
        ),
        ("shared-json-schema-tests", [py, "-m", "unittest", "skills._shared.test_json_schema_validator", "-v"], REPO_ROOT, None),
        (
            "voc-contract-tests-cva",
            [py, "-m", "unittest", "discover", "-s", "skills/cbec-customer-voice-analyzer/tests", "-p", "test_contract.py"],
            REPO_ROOT,
            None,
        ),
        (
            "voc-contract-tests-dva",
            [py, "-m", "unittest", "discover", "-s", "skills/da-voc-sentiment-analyzer/tests", "-p", "test_contract.py"],
            REPO_ROOT,
            None,
        ),
        (
            "voc-contract-tests-vsp",
            [py, "-m", "unittest", "discover", "-s", "skills/voc-single-post-intelligence-mining/tests", "-p", "test_contract.py"],
            REPO_ROOT,
            None,
        ),
        (
            "voc-contract-tests-dss",
            [py, "-m", "unittest", "discover", "-s", "skills/da-social-sentiment-tracker/tests", "-p", "test_contract.py"],
            REPO_ROOT,
            None,
        ),
        ("governance-unit-tests", [py, "-m", "unittest", "discover", "-s", "scripts/tests", "-p", "test_*.py"], REPO_ROOT / "layout", None),
        (
            "backend-pytest",
            [backend_py, "-m", "pytest", "tests/", "-q", "--tb=short"],
            REPO_ROOT / "src" / "backend",
            {"LUTE_TESTING": "1", "PYTHONPATH": "."},
        ),
    ]

    steps.insert(
        11,
        ("xpert-exam-packs-check", [py, "scripts/build_xpert_exam_packs.py", "--check"], REPO_ROOT, None),
    )

    s5_contracts = REPO_ROOT / "scripts" / "upgrade_s5_contracts.py"
    if s5_contracts.is_file():
        steps.insert(
            11,
            ("s5-contract-coverage-check", [py, "scripts/upgrade_s5_contracts.py", "--check"], REPO_ROOT, None),
        )

    market_compiler = REPO_ROOT / "scripts" / "compile_sanbao_market.py"
    if market_compiler.is_file():
        steps.insert(
            11,
            ("sanbao-market-compiler-check", [py, "scripts/compile_sanbao_market.py", "--check"], REPO_ROOT, None),
        )

    # 生成型 workflow 技能与对端契约快照紧贴市场编译器校验；11/12 = 插在 market-compiler 之前
    workflow_skills = REPO_ROOT / "scripts" / "build_workflow_skills.py"
    if workflow_skills.is_file():
        steps.insert(
            11,
            ("workflow-orchestration-check", [py, "scripts/build_workflow_skills.py", "--check"], REPO_ROOT, None),
        )

    contract_snapshot = REPO_ROOT / "scripts" / "check_sanbao_contract_snapshot.py"
    if contract_snapshot.is_file():
        steps.insert(
            12,
            ("sanbao-contract-snapshot-check", [py, "scripts/check_sanbao_contract_snapshot.py"], REPO_ROOT, None),
        )

    if args.full:
        npx = shutil.which("npx")
        pnpm = shutil.which("pnpm")
        if npx:
            steps.append(
                (
                    "pyright-governance",
                    [
                        npx,
                        "--yes",
                        "pyright@1.1.411",
                        "scripts/_common.py",
                        "scripts/sync_graph_runtime_maps.py",
                        "scripts/sync_runtime_registry.py",
                        "scripts/evaluate_skill_discovery.py",
                        "scripts/evaluate_voc_execution_quality.py",
                        "scripts/validate_voc_execution_review.py",
                        "scripts/evaluate_skill_graph_scales.py",
                        "scripts/validate_graph_consistency.py",
                        "scripts/tests/test_runtime_governance.py",
                    ],
                    REPO_ROOT / "layout",
                    {"PYTHONPATH": ".."},
                )
            )
        if pnpm:
            steps.append(("frontend-tsc", [pnpm, "exec", "tsc", "--noEmit"], REPO_ROOT / "src" / "frontend", None))
            steps.append(("frontend-build", [pnpm, "build"], REPO_ROOT / "src" / "frontend", None))

    failed = 0
    for name, argv, cwd, env_extra in steps:
        ok, elapsed, out = _run_step(name, argv, cwd=cwd, env_extra=env_extra)
        status = "PASS" if ok else "FAIL"
        print(f"[{status}] {name} ({elapsed:.2f}s)")
        if not ok:
            failed += 1
            tail = "\n".join(out.splitlines()[-25:])
            print(tail, file=sys.stderr)

    if failed:
        print(f"\nGATE FAILED: {failed} check(s) failed.", file=sys.stderr)
        return 1
    print(f"\nGATE PASSED: all {len(steps) + 1} checks green.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
