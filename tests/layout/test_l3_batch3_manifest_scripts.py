from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[2]
FIXTURE_MANIFEST = (
    "tests/fixtures/l3-batch3-manifest-evidence-package/"
    "l3-batch3-redacted-export-manifest-fixture-20260613-01.json"
)
FIXTURE_MANIFEST_GLOB = (
    "tests/fixtures/l3-batch3-manifest-evidence-package/"
    "l3-batch3-redacted-export-manifest-fixture-*.json"
)


def run_batch3_command(*args: str) -> None:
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


def test_l3_batch3_candidate_strategy_strict_gate() -> None:
    run_batch3_command(
        "layout/scripts/plan_l3_batch3_candidate_strategy.py",
        "--root",
        ".",
        "--strict",
    )


def test_l3_batch3_candidate_strategy_contract() -> None:
    payload = load_json("docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json")

    assert payload["strategy_mode"] == "candidate-pool-only"
    assert payload["strict_gate_status"] == "pass"
    assert payload["current_evidence_grade"] == "L2-fixture-or-dry-run"
    assert payload["target_evidence_grade_after_redacted_export"] == "L3-production-read-only"
    assert payload["pure_repository_local_remaining_count"] == 0
    assert payload["user_provided_candidate_count"] == 40
    assert payload["network_access_required"] is False
    assert payload["external_system_read_performed"] is False
    assert payload["live_side_effect_performed"] is False


def test_l3_batch3_manifest_validator_strict_gates() -> None:
    manifest_cases = (
        (
            "docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json",
            "--allow-template",
        ),
        (
            "docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json",
            "",
        ),
        (FIXTURE_MANIFEST, ""),
    )
    for manifest_path, optional_flag in manifest_cases:
        args = [
            "layout/scripts/validate_l3_batch3_user_export_manifest.py",
            "--root",
            ".",
            "--manifest",
            manifest_path,
            "--strict",
        ]
        if optional_flag:
            args.append(optional_flag)
        run_batch3_command(*args)


def test_l3_batch3_manifest_preflight_and_intake_strict_gates() -> None:
    run_batch3_command(
        "layout/scripts/build_l3_batch3_manifest_preflight_sop.py",
        "--root",
        ".",
        "--strict",
    )
    run_batch3_command(
        "layout/scripts/run_l3_batch3_manifest_intake_dry_run.py",
        "--root",
        ".",
        "--strict",
    )
    run_batch3_command(
        "layout/scripts/run_l3_batch3_manifest_intake_dry_run.py",
        "--root",
        ".",
        "--manifest-glob",
        FIXTURE_MANIFEST_GLOB,
        "--fail-on-empty",
        "--strict",
    )


def test_l3_batch3_manifest_evidence_package_plan_and_fixture_collector() -> None:
    run_batch3_command(
        "layout/scripts/plan_l3_batch3_manifest_evidence_package.py",
        "--root",
        ".",
        "--manifest-glob",
        FIXTURE_MANIFEST_GLOB,
        "--fail-on-empty",
        "--strict",
    )
    run_batch3_command(
        "layout/scripts/collect_l3_batch3_manifest_evidence_package.py",
        "--root",
        ".",
        "--manifest",
        FIXTURE_MANIFEST,
        "--fixture-mode",
        "--strict",
    )


def test_l3_batch3_fixture_collector_contract() -> None:
    payload = load_json(
        "docs/workflows/workflow-l3-batch3-manifest-evidence-package-collector-data-stable.json"
    )

    assert payload["collection_mode"] == "fixture-dry-run"
    assert payload["fixture_mode"] is True
    assert payload["strict_gate_status"] == "pass"
    assert payload["evidence_grade"] == "L2-fixture-or-dry-run"
    assert payload["source_file_bytes_read_for_checksum"] is True
    assert payload["source_file_content_embedded"] is False
    assert payload["network_access_required"] is False
    assert payload["external_system_read_performed"] is False
    assert payload["live_side_effect_performed"] is False
