#!/usr/bin/env python3
"""Export and verify public non-exam demo samples for Batch 3 (E9-E12, 16 packs)."""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.compile_store_workflow_pack import canonical_json_bytes, sha256_bytes
from workflows_store._shared.cleanroom_scanner import scan_json_document
from workflows_store._shared.deliverable_view_guard import dry_render_deliverable_view
from workflows_store._shared.gt_batch3_e9_e10_assertions import WF6_BATCH3_E9_E10_SLUGS, verify_batch3_e9_e10_positive_math
from workflows_store._shared.gt_batch3_e11_e12_assertions import WF7_BATCH3_E11_E12_SLUGS, verify_batch3_e11_e12_positive_math
from workflows_store._shared.schema_202012 import validate_instance_202012

SAMPLE_SCHEMA_VERSION = "workflow_public_sample.v1"
_DEC_STR_RE = re.compile(r"^-?\d+(?:\.\d+)?$")
_HUNDRED = Decimal("100")


def _load_json(path: Path, label: str, errors: list[str]) -> Any | None:
    if not path.is_file():
        errors.append(f"MISSING_FILE: {label}")
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        errors.append(f"INVALID_JSON: {label}: {exc}")
        return None


def _find_missing_columns(inputs: dict[str, Any], uploads: list[dict[str, Any]]) -> list[str]:
    missing: list[str] = []
    for spec in uploads:
        slot, is_req = str(spec["slot"]), bool(spec.get("required", False))
        req_cols = [str(c) for c in spec.get("required_columns", [])]
        table = inputs.get(slot)
        if table is None and is_req:
            missing.extend(f"{slot}.{c}" for c in req_cols)
        elif isinstance(table, dict) and (is_req or table.get("columns") or table.get("rows")):
            present = {str(c) for c in table.get("columns", [])}
            missing.extend(f"{slot}.{col}" for col in req_cols if col not in present)
    return sorted(missing)


def _walk(node: Any, ptr: str, *, strings: set[str] | None = None, ids: list[tuple[str, str]] | None = None, decs: set[Decimal] | None = None) -> None:
    if isinstance(node, dict):
        for k, v in node.items():
            ks, cptr = str(k), f"{ptr}/{k}"
            if ids is not None and ks.endswith("_id") and isinstance(v, str):
                ids.append((cptr, v))
            _walk(v, cptr, strings=strings, ids=ids, decs=decs)
    elif isinstance(node, list):
        for i, item in enumerate(node):
            _walk(item, f"{ptr}/{i}", strings=strings, ids=ids, decs=decs)
    elif isinstance(node, str):
        if strings is not None:
            strings.add(node)
        if decs is not None and _DEC_STR_RE.match(node) and abs(Decimal(node)) >= _HUNDRED:
            decs.add(Decimal(node))


def _row_fingerprints(inputs: dict[str, Any]) -> set[str]:
    fps: set[str] = set()
    for val in inputs.values():
        if isinstance(val, dict) and isinstance(val.get("rows"), list):
            for row in val["rows"]:
                if isinstance(row, dict):
                    pairs = [[str(k), row[k]] for k in sorted(row) if not str(k).endswith("_id")]
                    fps.add(sha256_bytes(canonical_json_bytes(pairs)))
    return fps


def _check_anti_leakage(pack_dir: Path, sample_id: str, inputs: dict[str, Any], errors: list[str]) -> None:
    gt_dir = pack_dir / "golden_eval"
    gt_files = sorted(gt_dir.rglob("*.json")) if gt_dir.is_dir() else []
    fx_files = sorted((gt_dir / "fixtures").glob("*.json")) if (gt_dir / "fixtures").is_dir() else []
    if not gt_files or not fx_files:
        errors.append(f"{sample_id}: AL_MISSING_GOLDEN_EVAL under {pack_dir.name}/golden_eval")
        return

    golden_strings: set[str] = set()
    for gpath in gt_files:
        if (gdoc := _load_json(gpath, gpath.relative_to(pack_dir).as_posix(), errors)) is not None:
            _walk(gdoc, "", strings=golden_strings)

    sample_ids: list[tuple[str, str]] = []
    sample_decs: set[Decimal] = set()
    _walk(inputs, "", ids=sample_ids, decs=sample_decs)
    for ptr, val in sample_ids:
        if not val.startswith("DEMO-"):
            errors.append(f"{sample_id}: AL-1 id at {ptr} must start with 'DEMO-', got {val!r}")
        if val in golden_strings:
            errors.append(f"{sample_id}: AL-1 id at {ptr} leaked from golden_eval: {val!r}")

    golden_decs, golden_fps, golden_hashes = set[Decimal](), set[str](), set[str]()
    for fpath in fx_files:
        fdoc = _load_json(fpath, fpath.relative_to(pack_dir).as_posix(), errors)
        fx_inp = fdoc.get("inputs") if isinstance(fdoc, dict) else None
        if isinstance(fx_inp, dict):
            _walk(fx_inp, "", decs=golden_decs)
            golden_fps.update(_row_fingerprints(fx_inp))
            golden_hashes.add(sha256_bytes(canonical_json_bytes(fx_inp)))

    if dec_overlap := sorted(str(d) for d in (sample_decs & golden_decs)):
        errors.append(f"{sample_id}: AL-2 decimal overlap (|d|>=100) with golden fixtures: {dec_overlap[:10]}")
    if row_overlap := sorted(_row_fingerprints(inputs) & golden_fps):
        errors.append(f"{sample_id}: AL-3 table row fingerprint overlap with golden fixtures ({len(row_overlap)} row(s))")
    if sha256_bytes(canonical_json_bytes(inputs)) in golden_hashes:
        errors.append(f"{sample_id}: AL-4 sample inputs canonical SHA-256 matches a golden fixture")


def verify_public_sample(pack_dir: Path, repo_root: Path = REPO_ROOT) -> list[str]:
    """Fail-closed verification of one pack's public_sample.json (schema, cleanroom, math, AL-1..4)."""
    errors: list[str] = []
    slug = pack_dir.name
    docs = {f: _load_json(pack_dir / f, f"{slug}/{f}", errors) for f in ("public_sample.json", "input.schema.json", "output.schema.json", "view_template.json", "workflow_ir.json")}
    sample = docs["public_sample.json"]
    if not isinstance(sample, dict):
        return errors or [f"{slug}: public_sample.json must be a JSON object"]
    if sample.get("schema_version") != SAMPLE_SCHEMA_VERSION:
        errors.append(f"{slug}: schema_version must be {SAMPLE_SCHEMA_VERSION!r}, got {sample.get('schema_version')!r}")
    if sample.get("slug") != slug:
        errors.append(f"{slug}: slug mismatch ({sample.get('slug')!r} != {slug!r})")
    sample_id = sample.get("sample_id")
    if not isinstance(sample_id, str) or not sample_id.startswith("DEMO-"):
        errors.append(f"{slug}: sample_id must be a str starting with 'DEMO-', got {sample_id!r}")
        sample_id = f"DEMO-INVALID-{slug}"

    mirror = repo_root / "layout" / "soul_seller_sanitization_rules.v1.json"
    for hit in scan_json_document(sample, file_role="generic", doc_name="public_sample.json", mirror_path=mirror):
        errors.append(f"{sample_id}: CLEANROOM[{hit['layer']}:{hit['rule_id']}] {hit['pointer']}: {hit['matched']}")

    inputs, expected = sample.get("inputs"), sample.get("expected_output")
    if not isinstance(inputs, dict) or not isinstance(expected, dict):
        return errors + [f"{sample_id}: inputs and expected_output must be JSON objects"]
    if isinstance(docs["input.schema.json"], dict):
        errors.extend(validate_instance_202012(docs["input.schema.json"], inputs, label=f"{sample_id}.inputs"))
    if isinstance(docs["output.schema.json"], dict):
        errors.extend(validate_instance_202012(docs["output.schema.json"], expected, label=f"{sample_id}.expected_output"))
    if isinstance(docs["view_template.json"], dict):
        errors.extend(f"{sample_id}.view: {e}" for e in dry_render_deliverable_view(docs["view_template.json"], expected))
    if isinstance(docs["workflow_ir.json"], dict):
        uploads = docs["workflow_ir.json"].get("stages", {}).get("input_gate", {}).get("tabular_uploads", [])
        if missing := _find_missing_columns(inputs, uploads if isinstance(uploads, list) else []):
            errors.append(f"{sample_id}: missing required columns in public sample: {missing}")
    if expected.get("verdict") == "INDETERMINATE_MISSING_INPUT":
        errors.append(f"{sample_id}: public sample verdict must not be INDETERMINATE_MISSING_INPUT")

    if slug in WF7_BATCH3_E11_E12_SLUGS:
        verify_batch3_e11_e12_positive_math(slug, sample_id, inputs, expected, errors)
    else:
        verify_batch3_e9_e10_positive_math(slug, sample_id, inputs, expected, errors)
    _check_anti_leakage(pack_dir, sample_id, inputs, errors)
    return errors


def _atomic_write_bytes(path: Path, data: bytes) -> None:
    tmp = path.with_name(f".{path.name}.tmp")
    with tmp.open("wb") as fh:
        fh.write(data)
        fh.flush()
        os.fsync(fh.fileno())
    os.replace(tmp, path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--all", action="store_true", help="Export or check all 16 Batch 3 E9-E12 public samples")
    parser.add_argument("--check", action="store_true", help="100% read-only verification of source & _dist_samples/")
    parser.add_argument("--out-dir", type=Path, default=REPO_ROOT / "workflows_store" / "_dist_samples")
    args = parser.parse_args(argv)

    store_dir, slugs = REPO_ROOT / "workflows_store", sorted(WF6_BATCH3_E9_E10_SLUGS | WF7_BATCH3_E11_E12_SLUGS)
    errors, rendered = list[str](), dict[str, bytes]()
    for slug in slugs:
        pack_dir = store_dir / slug
        pack_errs = verify_public_sample(pack_dir, REPO_ROOT)
        errors.extend(pack_errs)
        if not pack_errs:
            rendered[slug] = canonical_json_bytes(json.loads((pack_dir / "public_sample.json").read_text(encoding="utf-8")))

    if args.check:
        expected_names = {f"{s}.json" for s in slugs}
        if not args.out_dir.is_dir():
            errors.append(f"MISSING_DIST_SAMPLES_DIR: {args.out_dir.name}")
        else:
            errors.extend(f"EXTRA_DIST_SAMPLE_ENTRY: {c.name}" for c in sorted(args.out_dir.iterdir(), key=lambda p: p.name) if c.is_dir() or c.name not in expected_names)
            for slug in slugs:
                dst = args.out_dir / f"{slug}.json"
                if not dst.is_file():
                    errors.append(f"MISSING_DIST_SAMPLE: {slug}.json")
                elif slug in rendered and dst.read_bytes() != rendered[slug]:
                    errors.append(f"DRIFTED_DIST_SAMPLE: {slug}.json")
    if errors:
        for err in errors:
            print(f"FAIL: {err}", file=sys.stderr)
        return 1
    if not args.check:
        args.out_dir.mkdir(parents=True, exist_ok=True)
        for slug in slugs:
            _atomic_write_bytes(args.out_dir / f"{slug}.json", rendered[slug])
    verb = "verified byte-for-byte" if args.check else "exported"
    print(f"OK: {len(slugs)} public sample(s) {verb} in {args.out_dir.name}/")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
