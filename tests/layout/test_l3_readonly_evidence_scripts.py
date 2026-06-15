from __future__ import annotations

import subprocess
import sys
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[2]


def run_l3_command(*args: str) -> None:
    result = subprocess.run(
        (sys.executable, *args),
        cwd=REPO_ROOT,
        check=False,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stdout + result.stderr


def test_production_readonly_plan_strict_gate() -> None:
    run_l3_command("layout/scripts/plan_production_readonly_evidence.py", "--root", ".", "--strict")


def test_l3_readonly_collection_batch_plans_strict_gate() -> None:
    for batch_id in ("local-assets-batch1", "local-assets-batch2"):
        run_l3_command(
            "layout/scripts/plan_l3_readonly_evidence_collection.py",
            "--root",
            ".",
            "--batch-id",
            batch_id,
            "--strict",
        )


def test_l3_readonly_evidence_packages_strict_gate() -> None:
    package_pairs = (
        (
            "docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json",
            "docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md",
        ),
        (
            "docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json",
            "docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md",
        ),
    )
    for package_json, package_md in package_pairs:
        run_l3_command(
            "layout/scripts/validate_l3_readonly_evidence_package.py",
            "--root",
            ".",
            "--package",
            package_json,
            "--package-md",
            package_md,
            "--strict",
        )


def test_l3_readonly_evidence_registry_strict_gate() -> None:
    run_l3_command("layout/scripts/build_l3_readonly_evidence_registry.py", "--root", ".", "--strict")
