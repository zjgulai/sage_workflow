from __future__ import annotations

import subprocess
import sys
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[2]


def run_foundation_command(*args: str) -> None:
    result = subprocess.run(
        (sys.executable, *args),
        cwd=REPO_ROOT,
        check=False,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stdout + result.stderr


def test_skill_csv_sync_smoke_gate() -> None:
    run_foundation_command("layout/scripts/sync_skills.py", "--dry-run")


def test_master_index_sync_smoke_gate() -> None:
    run_foundation_command("layout/scripts/sync_master_index.py", "--dry-run")


def test_graph_consistency_smoke_gate() -> None:
    run_foundation_command("layout/scripts/validate_graph_consistency.py")
