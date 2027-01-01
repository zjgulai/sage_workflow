#!/usr/bin/env python3
"""Deterministic cleanroom compiler for Sage Store workflow packs (WF-1A)."""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from workflows_store._shared.cleanroom_scanner import scan_json_document
from workflows_store._shared.deliverable_view_guard import validate_deliverable_view
from workflows_store._shared.schema_202012 import check_metaschema_202012, validate_instance_202012

SIBLING_FILES: tuple[str, ...] = ("workflow_ir.json", "input.schema.json", "output.schema.json", "view_template.json")
PACK_SOURCE_FILES: tuple[str, ...] = ("meta.json",) + SIBLING_FILES
SLUG_RE = re.compile(r"^[a-z0-9][a-z0-9-]{1,39}$")
DIST_MANIFEST_VERSION = "workflow_pack.dist_manifest.v1"
COMPILER_ID = "scripts/compile_store_workflow_pack.py"


class CompileError(ValueError):
    """Raised when a store workflow pack fails compile-time gates."""


def canonical_json_bytes(obj: Any) -> bytes:
    return (json.dumps(obj, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _load_json(path: Path) -> Any:
    if not path.is_file():
        raise CompileError(f"MISSING_FILE: {path.name}")
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise CompileError(f"INVALID_JSON: {path.name}: {exc}") from exc


def discover_pack_dirs(store_dir: Path | None = None) -> list[Path]:
    root = store_dir if store_dir is not None else REPO_ROOT / "workflows_store"
    if not root.is_dir():
        return []
    return sorted(p for p in root.iterdir() if p.is_dir() and not p.name.startswith(("_", ".")))


def load_reserved_slugs(repo_root: Path = REPO_ROOT) -> set[str]:
    """Union of 852 Store reserved slugs, local skills/, and presets/workflows.json IDs."""
    reserved_doc = _load_json(repo_root / "workflows_store" / "_schemas" / "store_852_reserved_slugs.json")
    if not isinstance(reserved_doc, dict) or not isinstance(reserved_doc.get("reserved_slugs"), list):
        raise CompileError("INVALID_RESERVED_SLUGS_MANIFEST")
    reserved = {s for s in reserved_doc["reserved_slugs"] if isinstance(s, str)}
    skills_dir = repo_root / "skills"
    if skills_dir.is_dir():
        reserved.update(p.name for p in skills_dir.iterdir() if p.is_dir() and p.name != "_shared" and not p.name.startswith("."))
    presets_path = repo_root / "presets" / "workflows.json"
    if presets_path.is_file():
        presets_doc = _load_json(presets_path)
        if isinstance(presets_doc, dict):
            reserved.update(wf["id"] for wf in presets_doc.get("workflows", []) if isinstance(wf, dict) and isinstance(wf.get("id"), str))
    return reserved


def check_dist_dir_hygiene(dist_pack_dir: Path, slug: str) -> list[str]:
    """Assert compiled pack dir has exact 5 JSON files and zero extra files/subdirs."""
    errors: list[str] = []
    expected, present = set(PACK_SOURCE_FILES), set()
    for child in sorted(dist_pack_dir.iterdir(), key=lambda p: p.name):
        if child.is_dir():
            tag = "GOLDEN_EVAL_LEAKED" if child.name == "golden_eval" else "EXTRA_DIST_DIR"
            errors.append(f"{tag}: {slug}/{child.name}/")
        elif child.name not in expected:
            errors.append(f"EXTRA_DIST_FILE: {slug}/{child.name}")
        else:
            present.add(child.name)
    errors.extend(f"MISSING_DIST_FILE: {slug}/{m}" for m in sorted(expected - present))
    return errors


def prepare_pack_artifacts(
    pack_dir: Path, reserved_slugs: set[str], repo_root: Path = REPO_ROOT
) -> tuple[dict[str, Any], dict[str, bytes]]:
    """Validate and render a pack in memory before emitting files."""
    if not pack_dir.is_dir():
        raise CompileError(f"PACK_DIR_NOT_FOUND: {pack_dir.name}")
    slug = pack_dir.name
    if len(slug) > 40 or not SLUG_RE.match(slug):
        raise CompileError(f"INVALID_SLUG: {slug!r} must match ^[a-z0-9][a-z0-9-]{{1,39}}$")
    if slug in reserved_slugs:
        raise CompileError(f"RESERVED_SLUG_COLLISION: {slug}")

    docs = {fname: _load_json(pack_dir / fname) for fname in PACK_SOURCE_FILES}
    meta, wf_ir = docs["meta.json"], docs["workflow_ir.json"]
    inp_schema, out_schema, view_tpl = docs["input.schema.json"], docs["output.schema.json"], docs["view_template.json"]

    if not isinstance(meta, dict) or meta.get("slug") != slug:
        raise CompileError(f"SLUG_MISMATCH: dir={slug!r} meta={meta.get('slug') if isinstance(meta, dict) else None!r}")
    if not isinstance(wf_ir, dict) or wf_ir.get("slug") != slug:
        raise CompileError(f"SLUG_MISMATCH: workflow_ir.slug != {slug!r}")
    if not isinstance(view_tpl, dict) or view_tpl.get("workflow_slug") != slug:
        raise CompileError(f"SLUG_MISMATCH: view_template.workflow_slug != {slug!r}")

    rendered: dict[str, bytes] = {f: canonical_json_bytes(docs[f]) for f in SIBLING_FILES}
    compiled_meta = copy.deepcopy(meta)
    compiled_meta["file_sha256"] = {f: sha256_bytes(rendered[f]) for f in SIBLING_FILES}
    rendered["meta.json"] = canonical_json_bytes(compiled_meta)

    schemas_dir = repo_root / "workflows_store" / "_schemas"
    meta_schema = _load_json(schemas_dir / "workflow_pack.meta.v1.schema.json")
    ir_schema = _load_json(schemas_dir / "workflow_ir.v1.schema.json")
    d04_05_mirror = repo_root / "layout" / "soul_seller_sanitization_rules.v1.json"

    errors: list[str] = []
    errors.extend(validate_instance_202012(meta_schema, compiled_meta, label="meta.json"))
    errors.extend(validate_instance_202012(ir_schema, wf_ir, label="workflow_ir.json"))
    errors.extend(check_metaschema_202012(inp_schema, label="input.schema.json") if isinstance(inp_schema, dict) else ["input.schema.json must be object"])
    errors.extend(check_metaschema_202012(out_schema, label="output.schema.json") if isinstance(out_schema, dict) else ["output.schema.json must be object"])
    if isinstance(out_schema, dict):
        errors.extend(validate_deliverable_view(view_tpl, out_schema, view_schema_path=schemas_dir / "deliverable_view.v1.schema.json"))
    delivery = compiled_meta.get("delivery")
    if isinstance(delivery, dict) and delivery.get("seat_id") == delivery.get("reviewer_seat_id"):
        errors.append("SEAT_SEPARATION_VIOLATION: reviewer_seat_id must differ from seat_id")

    for fname in PACK_SOURCE_FILES:
        doc_obj = compiled_meta if fname == "meta.json" else docs[fname]
        role = "meta" if fname == "meta.json" else "generic"
        for hit in scan_json_document(doc_obj, file_role=role, doc_name=fname, mirror_path=d04_05_mirror):
            errors.append(f"CLEANROOM[{hit['layer']}:{hit['rule_id']}] {fname}{hit['pointer']}: {hit['matched']}")

    if errors:
        raise CompileError(f"Pack {slug} failed validation ({len(errors)} error(s)):\n" + "\n".join(errors[:20]))

    sorted_files = sorted(PACK_SOURCE_FILES)
    all_hashes = {fname: sha256_bytes(rendered[fname]) for fname in sorted_files}
    merkle = sha256_bytes("".join(f"{f}:{all_hashes[f]}\n" for f in sorted_files).encode("utf-8"))
    entry: dict[str, Any] = {
        "slug": slug,
        "store_id": str(compiled_meta["_internal_trace_meta"]["store_id"]),
        "pinned_version": str(compiled_meta["pinned_version"]),
        "engine_interface_version": str(compiled_meta["engine_interface_version"]),
        "rel_dir": Path(slug).as_posix(),
        "files": sorted_files,
        "file_sha256": all_hashes,
        "pack_merkle_sha256": merkle,
    }
    return entry, rendered


def compile_pack(
    pack_dir: Path, out_dir: Path, reserved_slugs: set[str], repo_root: Path = REPO_ROOT
) -> dict[str, Any]:
    """Validate and emit ONLY the 5 stripped JSON files into ``<out_dir>/<slug>/``."""
    entry, rendered = prepare_pack_artifacts(pack_dir, reserved_slugs, repo_root)
    target_dir = out_dir / str(entry["slug"])
    if target_dir.exists():
        shutil.rmtree(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    for fname in PACK_SOURCE_FILES:
        (target_dir / fname).write_bytes(rendered[fname])
    return entry


def build_dist_manifest(entries: list[dict[str, Any]]) -> dict[str, Any]:
    sorted_packs = sorted(entries, key=lambda item: str(item["slug"]))
    return {
        "schema_version": DIST_MANIFEST_VERSION,
        "compiler": COMPILER_ID,
        "pack_count": len(sorted_packs),
        "packs": sorted_packs,
    }


def check_pack_dist(
    pack_dir: Path, out_dir: Path, reserved_slugs: set[str], repo_root: Path = REPO_ROOT
) -> tuple[dict[str, Any] | None, list[str]]:
    """Read-only byte-for-byte parity & zero-leak check for one compiled pack."""
    try:
        entry, rendered = prepare_pack_artifacts(pack_dir, reserved_slugs, repo_root)
    except CompileError as exc:
        return None, [str(exc)]

    slug = str(entry["slug"])
    target_dir = out_dir / slug
    if not target_dir.is_dir():
        return entry, [f"MISSING_DIST_DIR: {slug}"]

    errors = check_dist_dir_hygiene(target_dir, slug)
    for fname in sorted(PACK_SOURCE_FILES):
        fpath = target_dir / fname
        if fpath.is_file() and fpath.read_bytes() != rendered[fname]:
            errors.append(f"DRIFTED_DIST_FILE: {slug}/{fname}")

    manifest_path = out_dir / "manifest.json"
    if not manifest_path.is_file():
        errors.append("MISSING_DIST_MANIFEST: manifest.json")
    else:
        try:
            manifest_doc = json.loads(manifest_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            errors.append(f"INVALID_DIST_MANIFEST: {exc}")
        else:
            packs = manifest_doc.get("packs") if isinstance(manifest_doc, dict) else None
            matched = [p for p in packs if isinstance(p, dict) and p.get("slug") == slug] if isinstance(packs, list) else []
            if len(matched) != 1 or matched[0] != entry:
                errors.append(f"DRIFTED_DIST_MANIFEST_ENTRY: {slug}")
    return entry, errors


def check_dist_parity(
    pack_dirs: list[Path], out_dir: Path, reserved_slugs: set[str], repo_root: Path = REPO_ROOT, *, full_manifest_check: bool = True
) -> list[str]:
    """Read-only parity check for target packs and (when --all) full manifest.json."""
    errors: list[str] = []
    entries: list[dict[str, Any]] = []
    expected_slugs: set[str] = set()
    for pack_dir in pack_dirs:
        entry, pack_errs = check_pack_dist(pack_dir, out_dir, reserved_slugs, repo_root)
        errors.extend(pack_errs)
        if entry is not None:
            entries.append(entry)
            expected_slugs.add(str(entry["slug"]))
    if full_manifest_check:
        manifest_path = out_dir / "manifest.json"
        expected_manifest = canonical_json_bytes(build_dist_manifest(entries))
        if not manifest_path.is_file():
            errors.append("MISSING_DIST_MANIFEST: manifest.json")
        elif manifest_path.read_bytes() != expected_manifest:
            errors.append("DRIFTED_DIST_MANIFEST: manifest.json")
        if out_dir.is_dir():
            errors.extend(
                f"EXTRA_DIST_TOP_ENTRY: {c.name}"
                for c in sorted(out_dir.iterdir(), key=lambda p: p.name)
                if c.name not in (expected_slugs | {"manifest.json"})
            )
    return errors


def _merge_single_slug_manifest(out_dir: Path, new_entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    manifest_path = out_dir / "manifest.json"
    if not manifest_path.is_file():
        return new_entries
    try:
        existing = json.loads(manifest_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return new_entries
    replaced = {str(e["slug"]) for e in new_entries}
    merged = list(new_entries)
    if isinstance(existing, dict) and isinstance(existing.get("packs"), list):
        merged.extend(
            item for item in existing["packs"]
            if isinstance(item, dict) and isinstance(item.get("slug"), str)
            and item["slug"] not in replaced and (out_dir / item["slug"]).is_dir()
        )
    return merged


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--all", action="store_true", help="Compile or check all packs under workflows_store/")
    mode.add_argument("--slug", help="Compile or check a single pack slug")
    parser.add_argument("--out-dir", type=Path, default=REPO_ROOT / "workflows_store" / "_dist")
    parser.add_argument("--check", action="store_true", help="100% read-only byte-for-byte parity check")
    args = parser.parse_args(argv)

    store_dir = REPO_ROOT / "workflows_store"
    pack_dirs = discover_pack_dirs(store_dir) if args.all else [store_dir / args.slug]
    if not pack_dirs:
        print("FAIL: no workflow packs discovered under workflows_store/", file=sys.stderr)
        return 1
    try:
        reserved_slugs = load_reserved_slugs(REPO_ROOT)
    except CompileError as exc:
        print(f"FAIL: {exc}", file=sys.stderr)
        return 1

    if args.check:
        errs = check_dist_parity(pack_dirs, args.out_dir, reserved_slugs, REPO_ROOT, full_manifest_check=bool(args.all))
        for err in errs:
            print(f"FAIL: {err}", file=sys.stderr)
        if errs:
            return 1
        print(f"OK: {len(pack_dirs)} compiled workflow pack(s) verified byte-for-byte in {args.out_dir.name}/")
        return 0

    try:
        args.out_dir.mkdir(parents=True, exist_ok=True)
        entries = [compile_pack(p, args.out_dir, reserved_slugs, REPO_ROOT) for p in pack_dirs]
    except CompileError as exc:
        print(f"FAIL: {exc}", file=sys.stderr)
        return 1
    if not args.all:
        entries = _merge_single_slug_manifest(args.out_dir, entries)
    (args.out_dir / "manifest.json").write_bytes(canonical_json_bytes(build_dist_manifest(entries)))
    print(f"OK: compiled {len(pack_dirs)} workflow pack(s) into {args.out_dir.name}/ (manifest packs={len(entries)})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
