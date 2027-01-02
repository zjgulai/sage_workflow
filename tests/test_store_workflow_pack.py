#!/usr/bin/env python3
"""Regression tests for Sage Store workflow pack compiler & V1..V5 gates (WF-1A)."""

from __future__ import annotations

import hashlib
import json
import shutil
import sys
from pathlib import Path
from typing import Any

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.compile_store_workflow_pack import (
    PACK_SOURCE_FILES,
    SIBLING_FILES,
    CompileError,
    build_dist_manifest,
    canonical_json_bytes,
    check_dist_parity,
    compile_pack,
    discover_pack_dirs,
    load_reserved_slugs,
)
from scripts.verify_store_workflow_pack import main as verify_main, verify_pack
from workflows_store._shared.gt_domain_assertions import verify_domain_positive_math
from workflows_store._shared.gt_growth_merch_assertions import verify_growth_merch_positive_math
from workflows_store._shared.gt_sourcing_3pl_assertions import verify_sourcing_3pl_positive_math
from workflows_store._shared.gt_risk_omni_assertions import verify_risk_omni_positive_math

CANARY_SLUG = "monthly-settlement-reconciliation"
CANARY_DIR = REPO_ROOT / "workflows_store" / CANARY_SLUG
WF1A_PY_FILES: tuple[str, ...] = (
    "workflows_store/_shared/__init__.py",
    "workflows_store/_shared/schema_202012.py",
    "workflows_store/_shared/cleanroom_scanner.py",
    "workflows_store/_shared/deliverable_view_guard.py",
    "workflows_store/_shared/gt_domain_assertions.py",
    "workflows_store/_shared/gt_growth_merch_assertions.py",
    "workflows_store/_shared/gt_sourcing_3pl_assertions.py",
    "workflows_store/_shared/gt_risk_omni_assertions.py",
    "workflows_store/_shared/gt_batch3_e9_e10_assertions.py",
    "workflows_store/_shared/gt_batch3_e11_e12_assertions.py",
    "workflows_store/_shared/gt_smoke_runner.py",
    "scripts/compile_store_workflow_pack.py",
    "scripts/verify_store_workflow_pack.py",
    "scripts/export_store_public_samples.py",
    "tests/test_store_workflow_pack.py",
    "tests/test_store_public_samples.py",
)


def _read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def _write_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _sync_meta_hashes(pack_dir: Path) -> None:
    meta = _read_json(pack_dir / "meta.json")
    meta["file_sha256"] = {
        fname: hashlib.sha256((pack_dir / fname).read_bytes()).hexdigest()
        for fname in SIBLING_FILES
    }
    _write_json(pack_dir / "meta.json", meta)


def _clone_canary(tmp_path: Path, slug: str = CANARY_SLUG) -> Path:
    dst = tmp_path / "packs" / slug
    shutil.copytree(CANARY_DIR, dst)
    if slug != CANARY_SLUG:
        meta = _read_json(dst / "meta.json")
        meta["slug"] = slug
        _write_json(dst / "meta.json", meta)
        wf_ir = _read_json(dst / "workflow_ir.json")
        wf_ir["slug"] = slug
        _write_json(dst / "workflow_ir.json", wf_ir)
        vt = _read_json(dst / "view_template.json")
        vt["workflow_slug"] = slug
        _write_json(dst / "view_template.json", vt)
        _sync_meta_hashes(dst)
    return dst


def test_positive_compile_and_verify_canary_pack(tmp_path: Path) -> None:
    out_dir = tmp_path / "dist"
    reserved = load_reserved_slugs(REPO_ROOT)

    entry = compile_pack(CANARY_DIR, out_dir, reserved, REPO_ROOT)
    (out_dir / "manifest.json").write_bytes(canonical_json_bytes(build_dist_manifest([entry])))

    pack_out = out_dir / CANARY_SLUG
    emitted = sorted(p.name for p in pack_out.iterdir())
    assert emitted == sorted(PACK_SOURCE_FILES)
    assert not (pack_out / "golden_eval").exists()

    manifest_text = (out_dir / "manifest.json").read_text(encoding="utf-8")
    assert ("/" + "Users" + "/") not in manifest_text

    parity_errs = check_dist_parity([CANARY_DIR], out_dir, reserved, REPO_ROOT, full_manifest_check=True)
    assert parity_errs == []

    ok, gates = verify_pack(CANARY_DIR, out_dir, REPO_ROOT, check_dist=True)
    assert ok, f"Canary verification failed: {gates}"
    for gate_id in ("V1", "V2", "V3", "V4", "V5"):
        assert gates[gate_id] == [], f"{gate_id} failed: {gates[gate_id]}"
    assert verify_main(["--slug", CANARY_SLUG, "--dist-dir", str(out_dir), "--check-compile"]) == 0


def test_reject_mgt_seat_and_same_reviewer_seat(tmp_path: Path) -> None:
    pack_mgt = _clone_canary(tmp_path / "mgt")
    meta = _read_json(pack_mgt / "meta.json")
    meta["delivery"]["seat_id"] = "MGT-001"
    _write_json(pack_mgt / "meta.json", meta)
    ok_mgt, gates_mgt = verify_pack(pack_mgt, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok_mgt
    assert gates_mgt["V1"] or gates_mgt["V3"]
    assert gates_mgt["V3"]

    pack_same = _clone_canary(tmp_path / "same")
    meta2 = _read_json(pack_same / "meta.json")
    meta2["delivery"]["reviewer_seat_id"] = meta2["delivery"]["seat_id"]
    _write_json(pack_same / "meta.json", meta2)
    ok_same, gates_same = verify_pack(pack_same, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok_same
    assert any("SEAT_SEPARATION_VIOLATION" in e for e in gates_same["V3"])


def test_reject_slug_over_40_chars(tmp_path: Path) -> None:
    long_slug = "a" * 41
    pack_dir = _clone_canary(tmp_path, slug=long_slug)
    reserved = load_reserved_slugs(REPO_ROOT)

    with pytest.raises(CompileError):
        compile_pack(pack_dir, tmp_path / "dist", reserved, REPO_ROOT)

    ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok
    assert gates["V3"]


@pytest.mark.parametrize(
    "colliding_slug",
    [
        "settlement-variance-hidden-fee-reconcile",
        "ab-test-setup",
        "content-review",
        "cross-site-pricing-retrospective",
    ],
)
def test_reject_reserved_slug_collisions(tmp_path: Path, colliding_slug: str) -> None:
    pack_dir = _clone_canary(tmp_path, slug=colliding_slug)
    reserved = load_reserved_slugs(REPO_ROOT)

    with pytest.raises(CompileError, match="RESERVED_SLUG_COLLISION"):
        compile_pack(pack_dir, tmp_path / "dist", reserved, REPO_ROOT)

    ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok
    assert any("RESERVED_SLUG_COLLISION" in e for e in gates["V3"])


@pytest.mark.parametrize(
    ("token", "expected_gate"),
    [
        ("7709" + "037541706960659", "V2"),
        ("\u68c9\u6735", "V2"),
        ("\u8c46\u5305", "V2"),
        ("Mom" + "cozy", "V2"),
        ("K" + "2", "V1"),
    ],
)
def test_reject_cleanroom_and_d04_05_tokens(tmp_path: Path, token: str, expected_gate: str) -> None:
    pack_dir = _clone_canary(tmp_path)
    meta = _read_json(pack_dir / "meta.json")
    meta["summary_en"] = f"{meta['summary_en']} marker {token}"
    _write_json(pack_dir / "meta.json", meta)

    ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok
    assert gates[expected_gate], f"Expected {expected_gate} hit for injected token, got {gates}"


def test_reject_remote_ref_in_input_schema(tmp_path: Path) -> None:
    pack_dir = _clone_canary(tmp_path)
    inp = _read_json(pack_dir / "input.schema.json")
    inp["properties"]["remote_probe"] = {"$ref": "https://example.invalid/ext.json"}
    _write_json(pack_dir / "input.schema.json", inp)
    _sync_meta_hashes(pack_dir)

    ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok
    assert any("REMOTE_REF_FORBIDDEN" in e for e in gates["V3"])


def test_reject_view_template_structural_violations(tmp_path: Path) -> None:
    # 1) Missing evidence_passport block
    pack_no_ep = _clone_canary(tmp_path / "no_ep")
    vt1 = _read_json(pack_no_ep / "view_template.json")
    vt1["blocks"] = [b for b in vt1["blocks"] if b.get("block_type") != "evidence_passport"]
    _write_json(pack_no_ep / "view_template.json", vt1)
    _sync_meta_hashes(pack_no_ep)
    ok1, gates1 = verify_pack(pack_no_ep, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok1 and (gates1["V3"] or gates1["V4"])

    # 2) Unknown 9th block type
    pack_9th = _clone_canary(tmp_path / "ninth")
    vt2 = _read_json(pack_9th / "view_template.json")
    vt2["blocks"].append({"block_id": "illegal_9th", "block_type": "custom_html_widget", "title_zh": "x"})
    _write_json(pack_9th / "view_template.json", vt2)
    _sync_meta_hashes(pack_9th)
    ok2, gates2 = verify_pack(pack_9th, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok2 and (gates2["V3"] or gates2["V4"])

    # 3) external_write_authorized: true
    pack_write = _clone_canary(tmp_path / "ext_write")
    vt3 = _read_json(pack_write / "view_template.json")
    vt3["external_write_authorized"] = True
    _write_json(pack_write / "view_template.json", vt3)
    _sync_meta_hashes(pack_write)
    ok3, gates3 = verify_pack(pack_write, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok3 and (gates3["V3"] or gates3["V4"])


def test_reject_dangling_pointer_in_view_template(tmp_path: Path) -> None:
    pack_dir = _clone_canary(tmp_path)
    vt = _read_json(pack_dir / "view_template.json")
    for block in vt["blocks"]:
        if block.get("block_type") == "verdict_banner":
            block["headline_pointer"] = "/nonexistent_field_xyz"
            break
    _write_json(pack_dir / "view_template.json", vt)
    _sync_meta_hashes(pack_dir)

    ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok
    assert gates["V4"]


def test_reject_leaked_golden_eval_in_compiled_dist(tmp_path: Path) -> None:
    out_dir = tmp_path / "dist"
    reserved = load_reserved_slugs(REPO_ROOT)
    entry = compile_pack(CANARY_DIR, out_dir, reserved, REPO_ROOT)
    (out_dir / "manifest.json").write_bytes(canonical_json_bytes(build_dist_manifest([entry])))

    leaked = out_dir / CANARY_SLUG / "golden_eval"
    leaked.mkdir()
    (leaked / "cases.json").write_text("{}\n", encoding="utf-8")

    parity_errs = check_dist_parity([CANARY_DIR], out_dir, reserved, REPO_ROOT, full_manifest_check=True)
    assert any("GOLDEN_EVAL_LEAKED" in e for e in parity_errs)

    ok, gates = verify_pack(CANARY_DIR, out_dir, REPO_ROOT, check_dist=True)
    assert not ok
    assert any("GOLDEN_EVAL_LEAKED" in e for e in gates["V2"])


def test_reject_broken_financial_identity_and_abstain_violation(tmp_path: Path) -> None:
    # 1) reconciliation_closure_delta != "0.00"
    pack_math = _clone_canary(tmp_path / "math")
    c1_path = pack_math / "golden_eval" / "expected_outputs" / "case_01_multicurrency_fx_recon.json"
    c1 = _read_json(c1_path)
    c1["deterministic_outputs"]["kpis"]["reconciliation_closure_delta"] = "0.05"
    _write_json(c1_path, c1)
    ok_math, gates_math = verify_pack(pack_math, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok_math
    assert gates_math["V5"]

    # 2) non-null deterministic_outputs on INDETERMINATE_MISSING_INPUT
    pack_abstain = _clone_canary(tmp_path / "abstain")
    c4_path = pack_abstain / "golden_eval" / "expected_outputs" / "case_04_missing_required_columns.json"
    c4 = _read_json(c4_path)
    c1_valid = _read_json(CANARY_DIR / "golden_eval" / "expected_outputs" / "case_01_multicurrency_fx_recon.json")
    c4["deterministic_outputs"] = c1_valid["deterministic_outputs"]
    _write_json(c4_path, c4)
    ok_abs, gates_abs = verify_pack(pack_abstain, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
    assert not ok_abs
    assert gates_abs["V5"]


def test_wf1a_python_files_respect_350_line_ceiling() -> None:
    for rel in WF1A_PY_FILES:
        path = REPO_ROOT / rel
        assert path.is_file(), f"Missing WF-1A file: {rel}"
        line_count = len(path.read_text(encoding="utf-8").splitlines())
        assert line_count <= 350, f"{rel} has {line_count} lines (ceiling is 350)"
    domain_lines = len((REPO_ROOT / "workflows_store/_shared/gt_domain_assertions.py").read_text(encoding="utf-8").splitlines())
    assert domain_lines <= 260, f"gt_domain_assertions.py has {domain_lines} lines (ceiling is 260)"
    growth_lines = len((REPO_ROOT / "workflows_store/_shared/gt_growth_merch_assertions.py").read_text(encoding="utf-8").splitlines())
    assert growth_lines <= 260, f"gt_growth_merch_assertions.py has {growth_lines} lines (ceiling is 260)"
    src3pl_lines = len((REPO_ROOT / "workflows_store/_shared/gt_sourcing_3pl_assertions.py").read_text(encoding="utf-8").splitlines())
    assert src3pl_lines <= 260, f"gt_sourcing_3pl_assertions.py has {src3pl_lines} lines (ceiling is 260)"
    risk_lines = len((REPO_ROOT / "workflows_store/_shared/gt_risk_omni_assertions.py").read_text(encoding="utf-8").splitlines())
    assert risk_lines <= 260, f"gt_risk_omni_assertions.py has {risk_lines} lines (ceiling is 260)"
    b3_lines = len((REPO_ROOT / "workflows_store/_shared/gt_batch3_e9_e10_assertions.py").read_text(encoding="utf-8").splitlines())
    assert b3_lines <= 260, f"gt_batch3_e9_e10_assertions.py has {b3_lines} lines (ceiling is 260)"


def test_gt_domain_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_domain_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_domain_assertions"]


def test_gt_growth_merch_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_growth_merch_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_growth_merch_assertions"]


def test_gt_sourcing_3pl_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_sourcing_3pl_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_sourcing_3pl_assertions"]


def test_gt_risk_omni_assertions_fail_closed_on_unknown_slug() -> None:
    errs: list[str] = []
    verify_risk_omni_positive_math("unknown-wf", "case_x", {}, {}, errs)
    assert errs == ["case_x: unsupported workflow slug 'unknown-wf' in gt_risk_omni_assertions"]


def test_discover_and_verify_all_present_workflow_packs(tmp_path: Path) -> None:
    pack_dirs = discover_pack_dirs(REPO_ROOT / "workflows_store")
    slugs = [p.name for p in pack_dirs]
    assert CANARY_SLUG in slugs
    for pack_dir in pack_dirs:
        ok, gates = verify_pack(pack_dir, tmp_path / "empty_dist", REPO_ROOT, check_dist=False)
        assert ok, f"{pack_dir.name} failed V1..V5: {gates}"
