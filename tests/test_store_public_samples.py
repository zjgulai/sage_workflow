#!/usr/bin/env python3
"""Tests for WF-6 (Batch 3 E9+E10) public demo samples and anti-leakage gates."""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path
from typing import Any

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.export_store_public_samples import main as export_main, verify_public_sample
from workflows_store._shared.gt_batch3_e9_e10_assertions import (
    WF6_BATCH3_E9_E10_SLUGS,
    verify_batch3_e9_e10_positive_math,
)

TARGET_SLUGS: tuple[str, ...] = tuple(sorted(WF6_BATCH3_E9_E10_SLUGS))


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
    assert export_main(["--all", "--check"]) == 0


def test_reject_golden_id_leak_al1(tmp_path: Path) -> None:
    slug = TARGET_SLUGS[0]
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
    assert any("AL-1" in e for e in errs), f"Expected AL-1 error, got {errs}"


def test_reject_tampered_closure_delta(tmp_path: Path) -> None:
    slug = TARGET_SLUGS[0]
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
    assert any(closure_keys[0] in e for e in errs), f"Expected closure math error, got {errs}"


def test_gt_batch3_e9_e10_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_batch3_e9_e10_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_batch3_e9_e10_assertions"]
