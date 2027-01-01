#!/usr/bin/env python3
"""Fail-closed 5-gate verifier (V1..V5) for Sage Store workflow packs (WF-1A)."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.compile_store_workflow_pack import (
    PACK_SOURCE_FILES,
    SIBLING_FILES,
    SLUG_RE,
    check_dist_dir_hygiene,
    check_dist_parity,
    check_pack_dist,
    discover_pack_dirs,
    load_reserved_slugs,
)
from workflows_store._shared.cleanroom_scanner import (
    scan_json_document,
    verify_d04_05_mirror_self_test,
)
from workflows_store._shared.deliverable_view_guard import validate_deliverable_view
from workflows_store._shared.gt_smoke_runner import run_gt_smoke
from workflows_store._shared.schema_202012 import check_metaschema_202012, validate_instance_202012

SEAT_ID_RE = re.compile(r"^AGT-0(?:0[1-9]|[1-4][0-9]|50)$")
LOCKED_CALCULATORS: frozenset[str] = frozenset(
    {
        "gross_margin_breakeven_roas",
        "first_leg_dimensional_freight",
        "listing_compliance_threshold",
        "tiered_1688_procurement_quote",
    }
)


def _sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _load_json_safe(path: Path, label: str, errs: list[str]) -> Any | None:
    if not path.is_file():
        errs.append(f"MISSING_FILE: {label}")
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        errs.append(f"INVALID_JSON: {label}: {exc}")
        return None


def _record_scan(
    doc: Any, *, file_role: str, doc_name: str, mirror: Path, v1_errs: list[str], v2_errs: list[str]
) -> None:
    for hit in scan_json_document(doc, file_role=file_role, doc_name=doc_name, mirror_path=mirror):
        msg = f"[{hit['rule_id']}] {doc_name}{hit['pointer']}: {hit['matched']}"
        (v1_errs if hit["layer"] == "D04-05" else v2_errs).append(msg)


def _scan_pack_and_golden(
    pack_dir: Path, docs: dict[str, Any], mirror: Path, v1_errs: list[str], v2_errs: list[str]
) -> None:
    for fname in PACK_SOURCE_FILES:
        if fname in docs:
            _record_scan(
                docs[fname],
                file_role="meta" if fname == "meta.json" else "generic",
                doc_name=fname,
                mirror=mirror,
                v1_errs=v1_errs,
                v2_errs=v2_errs,
            )
    golden_dir = pack_dir / "golden_eval"
    if golden_dir.is_dir():
        for gpath in sorted(golden_dir.rglob("*.json")):
            rel = gpath.relative_to(pack_dir).as_posix()
            gdoc = _load_json_safe(gpath, rel, v2_errs)
            if gdoc is not None:
                _record_scan(gdoc, file_role="generic", doc_name=rel, mirror=mirror, v1_errs=v1_errs, v2_errs=v2_errs)


def _check_v3_semantics(
    pack_dir: Path,
    docs: dict[str, Any],
    reserved_slugs: set[str],
    store_skill_slugs: set[str],
    schemas_dir: Path,
    v3_errs: list[str],
) -> None:
    meta_schema = _load_json_safe(schemas_dir / "workflow_pack.meta.v1.schema.json", "meta schema", v3_errs)
    ir_schema = _load_json_safe(schemas_dir / "workflow_ir.v1.schema.json", "ir schema", v3_errs)
    view_schema = _load_json_safe(schemas_dir / "deliverable_view.v1.schema.json", "view schema", v3_errs)

    meta, wf_ir = docs.get("meta.json"), docs.get("workflow_ir.json")
    inp_schema, out_schema, view_tpl = (
        docs.get("input.schema.json"),
        docs.get("output.schema.json"),
        docs.get("view_template.json"),
    )
    if isinstance(meta_schema, dict) and meta is not None:
        v3_errs.extend(validate_instance_202012(meta_schema, meta, label="meta.json"))
    if isinstance(ir_schema, dict) and wf_ir is not None:
        v3_errs.extend(validate_instance_202012(ir_schema, wf_ir, label="workflow_ir.json"))
    if isinstance(view_schema, dict) and view_tpl is not None:
        v3_errs.extend(validate_instance_202012(view_schema, view_tpl, label="view_template.json"))
    for sname, sdoc in (("input.schema.json", inp_schema), ("output.schema.json", out_schema)):
        if isinstance(sdoc, dict):
            v3_errs.extend(check_metaschema_202012(sdoc, label=sname))
        elif sdoc is not None:
            v3_errs.append(f"{sname} must be a JSON object")

    if not isinstance(meta, dict):
        return

    slug = meta.get("slug")
    if not isinstance(slug, str) or len(slug) > 40 or not SLUG_RE.match(slug):
        v3_errs.append(f"INVALID_SLUG: {slug!r} (must be <=40 chars matching ^[a-z0-9][a-z0-9-]{{1,39}}$)")
    else:
        if slug != pack_dir.name:
            v3_errs.append(f"SLUG_DIR_MISMATCH: meta.slug={slug!r} != dir={pack_dir.name!r}")
        if slug in reserved_slugs:
            v3_errs.append(f"RESERVED_SLUG_COLLISION: {slug!r}")
        if isinstance(wf_ir, dict) and wf_ir.get("slug") != slug:
            v3_errs.append(f"IR_SLUG_MISMATCH: {wf_ir.get('slug')!r} != {slug!r}")
        if isinstance(view_tpl, dict) and view_tpl.get("workflow_slug") != slug:
            v3_errs.append(f"VIEW_SLUG_MISMATCH: {view_tpl.get('workflow_slug')!r} != {slug!r}")

    if meta.get("engine_interface_version") != "mcp-v1":
        v3_errs.append(f"ENGINE_INTERFACE_INVALID: expected 'mcp-v1', got {meta.get('engine_interface_version')!r}")

    delivery = meta.get("delivery")
    meta_calcs: list[str] = []
    if isinstance(delivery, dict):
        seat_id, rev_id = delivery.get("seat_id"), delivery.get("reviewer_seat_id")
        if not isinstance(seat_id, str) or not SEAT_ID_RE.match(seat_id):
            v3_errs.append(f"INVALID_SEAT_ID: {seat_id!r} must be in AGT-001..AGT-050")
        if not isinstance(rev_id, str) or not SEAT_ID_RE.match(rev_id):
            v3_errs.append(f"INVALID_REVIEWER_SEAT_ID: {rev_id!r} must be in AGT-001..AGT-050")
        if isinstance(seat_id, str) and seat_id == rev_id:
            v3_errs.append(f"SEAT_SEPARATION_VIOLATION: reviewer_seat_id == seat_id ({seat_id})")
        for calc in delivery.get("required_calculators") or []:
            if not isinstance(calc, str) or calc not in LOCKED_CALCULATORS:
                v3_errs.append(f"UNKNOWN_CALCULATOR: meta.delivery.required_calculators contains {calc!r}")
            else:
                meta_calcs.append(calc)

    if isinstance(wf_ir, dict) and isinstance(wf_ir.get("stages"), dict):
        stages = wf_ir["stages"]
        dc = stages.get("deterministic_compute")
        if isinstance(dc, dict) and isinstance(dc.get("required_calculators"), list):
            ir_calcs: list[str] = []
            for calc in dc["required_calculators"]:
                if not isinstance(calc, str) or calc not in LOCKED_CALCULATORS:
                    v3_errs.append(f"UNKNOWN_CALCULATOR: workflow_ir contains {calc!r}")
                else:
                    ir_calcs.append(calc)
            if set(ir_calcs) != set(meta_calcs):
                v3_errs.append(f"CALCULATOR_SET_MISMATCH: meta={sorted(meta_calcs)} ir={sorted(ir_calcs)}")
        er = stages.get("expert_reasoning")
        if isinstance(er, dict) and isinstance(er.get("attached_skill_rubrics"), list):
            for rslug in er["attached_skill_rubrics"]:
                if not isinstance(rslug, str) or rslug not in store_skill_slugs:
                    v3_errs.append(f"UNKNOWN_ATTACHED_SKILL_RUBRIC: {rslug!r} not in 852 Store skill slugs")

    file_sha = meta.get("file_sha256")
    if not isinstance(file_sha, dict):
        v3_errs.append("MISSING_FILE_SHA256: meta.json must include file_sha256 map")
    else:
        for fname in SIBLING_FILES:
            fpath = pack_dir / fname
            if fpath.is_file():
                actual = _sha256_file(fpath)
                if file_sha.get(fname) != actual:
                    v3_errs.append(f"FILE_SHA256_MISMATCH: {fname} expected={file_sha.get(fname)!r} actual={actual!r}")


def verify_pack(
    pack_dir: Path,
    dist_dir: Path,
    repo_root: Path = REPO_ROOT,
    check_dist: bool = False,
) -> tuple[bool, dict[str, list[str]]]:
    """Run fail-closed V1..V5 gates on a single store workflow pack."""
    results: dict[str, list[str]] = {"V1": [], "V2": [], "V3": [], "V4": [], "V5": []}
    schemas_dir = repo_root / "workflows_store" / "_schemas"
    d04_05_mirror = repo_root / "layout" / "soul_seller_sanitization_rules.v1.json"

    results["V1"].extend(verify_d04_05_mirror_self_test(mirror_path=d04_05_mirror))

    docs: dict[str, Any] = {}
    for fname in PACK_SOURCE_FILES:
        loaded = _load_json_safe(pack_dir / fname, fname, results["V3"])
        if loaded is not None:
            docs[fname] = loaded

    _scan_pack_and_golden(pack_dir, docs, d04_05_mirror, results["V1"], results["V2"])

    reserved_slugs = load_reserved_slugs(repo_root)
    reserved_doc = _load_json_safe(schemas_dir / "store_852_reserved_slugs.json", "store_852_reserved_slugs.json", results["V3"])
    store_skill_slugs: set[str] = set()
    if isinstance(reserved_doc, dict) and isinstance(reserved_doc.get("store_skill_pack_slugs"), list):
        store_skill_slugs = {s for s in reserved_doc["store_skill_pack_slugs"] if isinstance(s, str)}
    else:
        results["V3"].append("INVALID_STORE_SKILL_SLUGS_LIST")

    slug = pack_dir.name
    dist_pack_dir = dist_dir / slug
    if dist_pack_dir.is_dir():
        results["V2"].extend(check_dist_dir_hygiene(dist_pack_dir, slug))
    elif check_dist:
        results["V2"].append(f"MISSING_DIST_DIR: {slug}")

    if check_dist:
        _, parity_errs = check_pack_dist(pack_dir, dist_dir, reserved_slugs, repo_root)
        for err in parity_errs:
            if err not in results["V2"]:
                results["V2"].append(err)

    _check_v3_semantics(pack_dir, docs, reserved_slugs, store_skill_slugs, schemas_dir, results["V3"])

    view_tpl, out_schema = docs.get("view_template.json"), docs.get("output.schema.json")
    if isinstance(view_tpl, dict) and isinstance(out_schema, dict):
        results["V4"].extend(
            validate_deliverable_view(view_tpl, out_schema, view_schema_path=schemas_dir / "deliverable_view.v1.schema.json")
        )
    else:
        results["V4"].append("SKIPPED_V4_MISSING_VIEW_OR_OUTPUT_SCHEMA")

    inp_schema, wf_ir = docs.get("input.schema.json"), docs.get("workflow_ir.json")
    if (
        isinstance(inp_schema, dict)
        and isinstance(out_schema, dict)
        and isinstance(view_tpl, dict)
        and isinstance(wf_ir, dict)
    ):
        ok_v5, errs_v5, _ = run_gt_smoke(
            pack_dir,
            input_schema=inp_schema,
            output_schema=out_schema,
            view_template=view_tpl,
            workflow_ir=wf_ir,
        )
        results["V5"].extend(errs_v5)
        if not ok_v5 and not errs_v5:
            results["V5"].append("GT_SMOKE_FAILED_WITHOUT_DETAILS")
    else:
        results["V5"].append("SKIPPED_V5_MISSING_SOURCE_FILES")

    return all(not errs for errs in results.values()), results


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--all", action="store_true", help="Verify all workflow packs under workflows_store/")
    mode.add_argument("--slug", help="Verify a single pack slug")
    parser.add_argument("--dist-dir", type=Path, default=REPO_ROOT / "workflows_store" / "_dist")
    parser.add_argument(
        "--check-dist",
        "--check-compile",
        dest="check_dist",
        action="store_true",
        help="Require compiled dist parity with compiler --check",
    )
    args = parser.parse_args(argv)

    store_dir = REPO_ROOT / "workflows_store"
    pack_dirs = discover_pack_dirs(store_dir) if args.all else [store_dir / args.slug]
    if not pack_dirs:
        print("FAIL: no workflow packs discovered under workflows_store/", file=sys.stderr)
        return 1

    overall_ok = True
    for pack_dir in pack_dirs:
        ok, gates = verify_pack(pack_dir, args.dist_dir, REPO_ROOT, check_dist=bool(args.check_dist))
        print(f"[PACK] {pack_dir.name}")
        for gate_name in ("V1", "V2", "V3", "V4", "V5"):
            errs = gates[gate_name]
            print(f"  {gate_name} {'PASS' if not errs else f'FAIL ({len(errs)})'}")
            for err in errs[:15]:
                print(f"    - {err}")
        overall_ok = overall_ok and ok

    if args.all and args.check_dist:
        dist_errs = check_dist_parity(pack_dirs, args.dist_dir, load_reserved_slugs(REPO_ROOT), REPO_ROOT, full_manifest_check=True)
        if dist_errs:
            overall_ok = False
            print(f"[DIST] FAIL ({len(dist_errs)})", file=sys.stderr)
            for err in dist_errs[:15]:
                print(f"  - {err}", file=sys.stderr)
    return 0 if overall_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
