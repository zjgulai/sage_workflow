from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[2]


def run_command(*args: str) -> None:
    result = subprocess.run(
        (sys.executable, *args),
        cwd=REPO_ROOT,
        check=False,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stdout + result.stderr


def load_json(path: str) -> dict:
    return json.loads((REPO_ROOT / path).read_text(encoding="utf-8"))


def test_l4_authorization_boundary_strict_gate() -> None:
    run_command("layout/scripts/plan_l4_authorization_boundary.py", "--root", ".", "--strict")


def test_l4_authorization_boundary_data_contract() -> None:
    payload = load_json("docs/workflows/workflow-l4-authorization-boundary-batch3-data-stable.json")

    assert payload["batch_id"] == "l4-authorization-boundary-batch3"
    assert payload["strict_gate_status"] == "pass"
    assert payload["live_side_effect_performed"] is False
    assert payload["external_system_read_performed"] is False
    assert payload["l4_skill_count"] == 16
    assert "human_confirm_decision" in payload["required_authorization_record_fields"]
    assert "external_send" in payload["blocked_action_counts"]


def test_historical_skill_name_governance_strict_gate() -> None:
    run_command("layout/scripts/plan_historical_skill_name_governance.py", "--root", ".", "--strict")


def test_historical_skill_name_governance_keeps_open_actions_visible() -> None:
    payload = load_json("docs/workflows/workflow-historical-skill-name-governance-data-stable.json")
    statuses = {
        entry["legacy_skill"]: entry["governance_status"]
        for entry in payload["entries"]
    }

    assert payload["strict_gate_status"] == "pass"
    assert payload["mutation_performed"] is False
    assert payload["file_move_performed"] is False
    assert payload["file_delete_performed"] is False
    assert payload["open_action_count"] == 4
    assert statuses["cbec-jungle-scout-analyzer"] == "blocked_missing_preferred_skill"
    assert statuses["bm-seo-geo-optimizer"] == "pending_archive_after_reference_update"
    assert statuses["scm-inventory-forecast-expert"] == "pending_archive_after_reference_update"
    assert statuses["scm-supplier-evaluation"] == "pending_archive_after_reference_update"
