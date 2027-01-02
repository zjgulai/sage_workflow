#!/usr/bin/env python3
"""Tests for Batch 3 (E9-E12, 16 packs) public demo samples and WF-7 contract locks."""

from __future__ import annotations

import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.compile_store_workflow_pack import PACK_SOURCE_FILES
from scripts.export_store_public_samples import main as export_main, verify_public_sample
from workflows_store._shared.gt_batch3_e9_e10_assertions import (
    WF6_BATCH3_E9_E10_SLUGS,
    verify_batch3_e9_e10_positive_math,
)
from workflows_store._shared.gt_batch3_e11_e12_assertions import (
    WF7_BATCH3_E11_E12_SLUGS,
    verify_batch3_e11_e12_positive_math,
)

WF7_EXPECTED_SLUGS: tuple[str, ...] = (
    "annual-budget-rolling-forecast",
    "fx-hedge-exposure-landed-cost",
    "group-kpi-variance-correction",
    "multilingual-complaint-sla-audit",
    "pr-media-sentiment-fact-audit",
    "presale-advisory-routing-guard",
    "retail-data-quality-lineage-gate",
    "retail-internal-control-audit",
)
TARGET_SLUGS: tuple[str, ...] = tuple(sorted(WF6_BATCH3_E9_E10_SLUGS | WF7_BATCH3_E11_E12_SLUGS))
TAMPER_SLUGS: tuple[str, ...] = (sorted(WF6_BATCH3_E9_E10_SLUGS)[0], WF7_EXPECTED_SLUGS[0])
_AGT_SEAT_RE = re.compile(r"^AGT-(?:00[1-9]|0[1-4][0-9]|050)$")


def _read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def _write_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _find_first_id_str(node: Any) -> str | None:
    if isinstance(node, dict):
        for k, v in node.items():
            if str(k).endswith("_id") and isinstance(v, str):
                return v
            found = _find_first_id_str(v)
            if found is not None:
                return found
    elif isinstance(node, list):
        for item in node:
            found = _find_first_id_str(item)
            if found is not None:
                return found
    return None


def _replace_first_id_str(node: Any, replacement: str) -> bool:
    if isinstance(node, dict):
        for k, v in node.items():
            if str(k).endswith("_id") and isinstance(v, str):
                node[k] = replacement
                return True
            if _replace_first_id_str(v, replacement):
                return True
    elif isinstance(node, list):
        for item in node:
            if _replace_first_id_str(item, replacement):
                return True
    return False


@pytest.mark.parametrize("slug", TARGET_SLUGS)
def test_public_sample_passes_all_gates(slug: str) -> None:
    pack_dir = REPO_ROOT / "workflows_store" / slug
    assert verify_public_sample(pack_dir, REPO_ROOT) == []


def test_export_public_samples_check_mode_green() -> None:
    assert WF7_BATCH3_E11_E12_SLUGS == frozenset(WF7_EXPECTED_SLUGS)
    assert len(TARGET_SLUGS) == 16
    assert export_main(["--all", "--check"]) == 0


def test_dist_samples_has_exact_16_json_files() -> None:
    dist_samples = REPO_ROOT / "workflows_store" / "_dist_samples"
    assert dist_samples.is_dir()
    entries = sorted(p for p in dist_samples.iterdir())
    assert all(p.is_file() and p.suffix == ".json" for p in entries)
    assert [p.name for p in entries] == sorted(f"{s}.json" for s in TARGET_SLUGS)
    assert len(entries) == 16


@pytest.mark.parametrize("slug", TAMPER_SLUGS)
def test_reject_golden_id_leak_al1(tmp_path: Path, slug: str) -> None:
    src = REPO_ROOT / "workflows_store" / slug
    dst = tmp_path / slug
    shutil.copytree(src, dst)

    fx_files = sorted((dst / "golden_eval" / "fixtures").glob("*.json"))
    assert fx_files, f"No golden fixtures found in {slug}"
    leaked_id = _find_first_id_str(_read_json(fx_files[0]).get("inputs", {}))
    assert leaked_id is not None, f"No *_id string found in golden fixture for {slug}"

    sample_path = dst / "public_sample.json"
    sample = _read_json(sample_path)
    assert _replace_first_id_str(sample["inputs"], leaked_id)
    _write_json(sample_path, sample)

    errs = verify_public_sample(dst, REPO_ROOT)
    assert any("AL-1" in e for e in errs), f"Expected AL-1 error for {slug}, got {errs}"


@pytest.mark.parametrize("slug", TAMPER_SLUGS)
def test_reject_tampered_closure_delta(tmp_path: Path, slug: str) -> None:
    src = REPO_ROOT / "workflows_store" / slug
    dst = tmp_path / slug
    shutil.copytree(src, dst)

    sample_path = dst / "public_sample.json"
    sample = _read_json(sample_path)
    kpis = sample["expected_output"]["deterministic_outputs"]["kpis"]
    closure_keys = [k for k in kpis if k.endswith("_closure_delta")]
    assert closure_keys, f"No *_closure_delta KPI found in {slug}"
    kpis[closure_keys[0]] = "0.05"
    _write_json(sample_path, sample)

    errs = verify_public_sample(dst, REPO_ROOT)
    assert any(closure_keys[0] in e for e in errs), f"Expected closure math error for {slug}, got {errs}"


def test_gt_batch3_e9_e10_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_batch3_e9_e10_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_batch3_e9_e10_assertions"]


def test_gt_batch3_e11_e12_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_batch3_e11_e12_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_batch3_e11_e12_assertions"]


def test_gt_batch3_e11_e12_assertions_line_ceiling() -> None:
    path = REPO_ROOT / "workflows_store" / "_shared" / "gt_batch3_e11_e12_assertions.py"
    lines = len(path.read_text(encoding="utf-8").splitlines())
    assert lines <= 260, f"gt_batch3_e11_e12_assertions.py has {lines} lines (ceiling is 260)"


@pytest.mark.parametrize("slug", WF7_EXPECTED_SLUGS)
def test_wf7_dist_exact_five_files_and_no_golden_eval(slug: str) -> None:
    dist_pack = REPO_ROOT / "workflows_store" / "_dist" / slug
    assert dist_pack.is_dir(), f"Missing compiled _dist dir for {slug}"
    emitted = sorted(p.name for p in dist_pack.iterdir())
    assert emitted == sorted(PACK_SOURCE_FILES)
    assert not (dist_pack / "golden_eval").exists()


@pytest.mark.parametrize("slug", WF7_EXPECTED_SLUGS)
def test_wf7_meta_contract_locks(slug: str) -> None:
    meta = _read_json(REPO_ROOT / "workflows_store" / slug / "meta.json")
    trace = meta["_internal_trace_meta"]
    delivery = meta["delivery"]
    assert trace["batch"] == "wf_batch7_treasury_cs"
    assert meta["engine_interface_version"] == "mcp-v1"
    assert meta["permission_tier"] == "read_only"
    assert meta["automation_slot"] is False
    assert delivery["duty_slot_ids"] == []
    seat_id = str(delivery["seat_id"])
    reviewer_id = str(delivery["reviewer_seat_id"])
    assert seat_id != reviewer_id
    assert _AGT_SEAT_RE.match(seat_id), f"Invalid seat_id {seat_id!r}"
    assert _AGT_SEAT_RE.match(reviewer_id), f"Invalid reviewer_seat_id {reviewer_id!r}"
