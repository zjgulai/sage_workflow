#!/usr/bin/env python3
"""Single-command fail-closed verification gate for lute_skills_starlink.

Runs syntax compilation, Registry/Graph/VOC governance checks, lexical routing
regression gate, generated workflow skills plus Sanbao contract-snapshot and
market compiler invariants, soul contracts-pin check, the full 72-file S5
contract test suite, contract tests, backend pytest, and optional full-stack
Pyright + Next.js build checks.

Fail-closed discipline (WP-02): every governance script step is mounted
unconditionally — a missing script makes the step FAIL instead of silently
skipping. CI must call this file as the single entry, not a copied step list.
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
    roots = (
        "skills",
        "src/backend/app",
        "src/backend/tests",
        "scripts",
        "layout/scripts",
        "workflows_store",
        "tests",
    )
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


Step = tuple[str, list[str], Path, dict[str, str] | None]


def discover_s5_contract_tests(repo_root: Path = REPO_ROOT) -> list[str]:
    return sorted(
        str(p.relative_to(repo_root)) for p in repo_root.glob("skills/*/tests/test_s5_contract.py")
    )


def build_steps(
    py: str,
    backend_py: str,
    tmp_dir: Path,
    repo_root: Path = REPO_ROOT,
    s5_tests: list[str] | None = None,
) -> list[Step]:
    """Core step list; unconditional. Order mirrors the previous gate output."""
    if s5_tests is None:
        s5_tests = discover_s5_contract_tests(repo_root)
    steps: list[Step] = [
        ("sync-skills-dry-run", [py, "scripts/sync_skills.py", "--dry-run"], repo_root / "layout", None),
        ("sync-master-index-dry-run", [py, "scripts/sync_master_index.py", "--dry-run"], repo_root / "layout", None),
        ("sync-graph-maps-check", [py, "scripts/sync_graph_runtime_maps.py", "--check"], repo_root / "layout", None),
        ("sync-runtime-registry-check", [py, "scripts/sync_runtime_registry.py", "--check"], repo_root / "layout", None),
        ("validate-graph-consistency", [py, "scripts/validate_graph_consistency.py"], repo_root / "layout", None),
        ("evaluate-skill-discovery", [py, "scripts/evaluate_skill_discovery.py", "--validate"], repo_root / "layout", None),
        (
            "evaluate-voc-discovery-fixtures",
            [
                py,
                "scripts/evaluate_skill_discovery.py",
                "--benchmark",
                "layout/benchmarks/voc-comment-analysis-fixtures.yaml",
                "--validate",
            ],
            repo_root / "layout",
            None,
        ),
        ("evaluate-voc-execution-quality", [py, "scripts/evaluate_voc_execution_quality.py", "--check"], repo_root / "layout", None),
        ("validate-voc-execution-review", [py, "scripts/validate_voc_execution_review.py", "--check"], repo_root / "layout", None),
        ("evaluate-skill-graph-s0", [py, "scripts/evaluate_skill_graph_scales.py", "--require-s0"], repo_root / "layout", None),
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
            repo_root,
            None,
        ),
        # 以下治理脚本步骤一律无条件挂载：脚本缺失 = 步骤 FAIL（fail-closed）
        ("workflow-orchestration-check", [py, "scripts/build_workflow_skills.py", "--check"], repo_root, None),
        ("workflow-single-source-check", [py, "scripts/validate_workflow_single_source.py"], repo_root / "layout", None),
        ("sanbao-contract-snapshot-check", [py, "scripts/check_sanbao_contract_snapshot.py"], repo_root, None),
        ("sanbao-market-compiler-check", [py, "scripts/compile_sanbao_market.py", "--check"], repo_root, None),
        ("s5-contract-coverage-check", [py, "scripts/upgrade_s5_contracts.py", "--check"], repo_root, None),
        ("xpert-exam-packs-check", [py, "scripts/build_xpert_exam_packs.py", "--check"], repo_root, None),
        ("soul-contracts-pin-check", [py, "scripts/check_soul_contracts_pin.py"], repo_root, None),
        ("seller-sanitization-rules-check", [py, "scripts/sync_seller_sanitization_rules.py", "--check"], repo_root, None),
        ("soul-capability-reference-check", [py, "scripts/sync_soul_capability_reference.py", "--check"], repo_root, None),
        ("capability-supply-map-check", [py, "scripts/sync_capability_supply_map.py", "--check"], repo_root / "layout", None),
        ("docs-scale-consistency", [py, "scripts/sync_docs_scale.py", "--check"], repo_root, None),
        ("admission-ledger-check", [backend_py, "scripts/verify_admission_ledger.py"], repo_root, None),
        (
            "store-workflow-pack-check",
            [backend_py, "scripts/verify_store_workflow_pack.py", "--all", "--check-dist"],
            repo_root,
            {"PYTHONPATH": "."},
        ),
    ]
    if s5_tests:
        steps.append(
            (
                "s5-contract-tests",
                [backend_py, "-m", "pytest", "-q", "--tb=short", "--import-mode=importlib", *s5_tests],
                repo_root,
                {"PYTHONPATH": "."},
            )
        )
    else:
        # 0 个 S5 契约测试本身就是事故，必须红，不得静默通过
        steps.append(
            (
                "s5-contract-tests",
                [py, "-c", "import sys; print('no skills/*/tests/test_s5_contract.py discovered'); sys.exit(1)"],
                repo_root,
                None,
            )
        )
    steps += [
        ("shared-json-schema-tests", [py, "-m", "unittest", "skills._shared.test_json_schema_validator", "-v"], repo_root, None),
        ("seller-sanitization-tests", [py, "-m", "unittest", "skills._shared.test_seller_sanitizer", "-v"], repo_root, None),
        ("shared-tests", [py, "skills/_shared/test_shared.py"], repo_root, {"PYTHONPATH": "."}),
        (
            "voc-contract-tests-cva",
            [py, "-m", "unittest", "discover", "-s", "skills/cbec-customer-voice-analyzer/tests", "-p", "test_contract.py"],
            repo_root,
            None,
        ),
        (
            "voc-contract-tests-dva",
            [py, "-m", "unittest", "discover", "-s", "skills/da-voc-sentiment-analyzer/tests", "-p", "test_contract.py"],
            repo_root,
            None,
        ),
        (
            "voc-contract-tests-vsp",
            [py, "-m", "unittest", "discover", "-s", "skills/voc-single-post-intelligence-mining/tests", "-p", "test_contract.py"],
            repo_root,
            None,
        ),
        (
            "voc-contract-tests-dss",
            [py, "-m", "unittest", "discover", "-s", "skills/da-social-sentiment-tracker/tests", "-p", "test_contract.py"],
            repo_root,
            None,
        ),
        ("governance-unit-tests", [py, "-m", "unittest", "discover", "-s", "scripts/tests", "-p", "test_*.py"], repo_root / "layout", None),
        (
            "store-workflow-pack-tests",
            [backend_py, "-m", "pytest", "tests/test_store_workflow_pack.py", "tests/test_store_public_samples.py", "-q", "--tb=short"],
            repo_root,
            {"PYTHONPATH": "."},
        ),
        (
            "backend-pytest",
            [backend_py, "-m", "pytest", "tests/", "-q", "--tb=short"],
            repo_root / "src" / "backend",
            {"LUTE_TESTING": "1", "PYTHONPATH": "."},
        ),
    ]
    return steps


def full_steps(repo_root: Path = REPO_ROOT) -> list[Step]:
    """--full extras: Pyright governance set + frontend gates when tooling exists."""
    steps: list[Step] = []
    npx = shutil.which("npx")
    pnpm = shutil.which("pnpm")
    if npx:
        pyright_cmd = [npx, "--yes", "pyright@1.1.411"]
        backend_py = _backend_python()
        if os.access(backend_py, os.X_OK):
            pyright_cmd += ["--pythonpath", backend_py]
        pyright_cmd += [
            "scripts/_common.py",
            "scripts/sync_graph_runtime_maps.py",
            "scripts/sync_runtime_registry.py",
            "scripts/evaluate_skill_discovery.py",
            "scripts/evaluate_voc_execution_quality.py",
            "scripts/validate_voc_execution_review.py",
            "scripts/evaluate_skill_graph_scales.py",
            "scripts/validate_graph_consistency.py",
            "scripts/tests/test_runtime_governance.py",
            "../workflows_store/_shared/schema_202012.py",
            "../workflows_store/_shared/cleanroom_scanner.py",
            "../workflows_store/_shared/deliverable_view_guard.py",
            "../workflows_store/_shared/gt_smoke_runner.py",
            "../scripts/compile_store_workflow_pack.py",
            "../scripts/verify_store_workflow_pack.py",
            "../tests/test_store_workflow_pack.py",
            "../workflows_store/_shared/gt_domain_assertions.py",
            "../workflows_store/_shared/gt_growth_merch_assertions.py",
            "../workflows_store/_shared/gt_sourcing_3pl_assertions.py",
            "../workflows_store/_shared/gt_risk_omni_assertions.py",
            "../workflows_store/_shared/gt_batch3_e9_e10_assertions.py",
            "../workflows_store/_shared/gt_batch3_e11_e12_assertions.py",
            "../scripts/export_store_public_samples.py",
            "../tests/test_store_public_samples.py",
        ]
        steps.append(
            (
                "pyright-governance",
                pyright_cmd,
                repo_root / "layout",
                {"PYTHONPATH": ".."},
            )
        )
    if pnpm:
        corepack_env = {"COREPACK_ENABLE_DOWNLOAD_PROMPT": "0"}
        steps.append(("frontend-tsc", [pnpm, "exec", "tsc", "--noEmit"], repo_root / "src" / "frontend", corepack_env))
        steps.append(("frontend-build", [pnpm, "build"], repo_root / "src" / "frontend", corepack_env))
    return steps


def _run_step(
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

    steps = build_steps(py, backend_py, tmp_dir)
    s5_count = len(discover_s5_contract_tests())
    if args.full:
        steps += full_steps()

    failed = 0
    for name, argv, cwd, env_extra in steps:
        ok, elapsed, out = _run_step(argv, cwd=cwd, env_extra=env_extra)
        status = "PASS" if ok else "FAIL"
        print(f"[{status}] {name} ({elapsed:.2f}s)")
        if not ok:
            failed += 1
            tail = "\n".join(out.splitlines()[-25:])
            print(tail, file=sys.stderr)

    if failed:
        print(f"\nGATE FAILED: {failed} check(s) failed.", file=sys.stderr)
        return 1
    print(f"\nGATE PASSED: all {len(steps) + 1} checks green (s5 contract tests mounted: {s5_count}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
