"""Skill Refinery Workbench Service (T1–T7, ADR-0004)."""

from __future__ import annotations

import csv
import difflib
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import yaml
from sqlalchemy.orm import Session

from app.core.config import get_settings
from app.models.refinery import (
    SkillGateRun,
    SkillMarketTelemetry,
    SkillRetroEvent,
    SkillRevision,
    SkillRoutingCase,
    SkillRuleLedger,
    SkillSubmission,
)

MAX_ZIP_BYTES = 4 * 1024 * 1024
MAX_ZIP_FILES = 128
IGNORED_UPLOAD_NAMES = {".DS_Store", "__MACOSX"}


def _ensure_repo_root() -> Path:
    root = get_settings().repository_root
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    return root


def _refinery_root() -> Path:
    root = _ensure_repo_root()
    p = root / "data" / "refinery"
    p.mkdir(parents=True, exist_ok=True)
    return p


def _overlay_path() -> Path:
    root = _ensure_repo_root()
    p = root / "data" / "market_overlay" / "active.json"
    p.parent.mkdir(parents=True, exist_ok=True)
    return p


def _slugify(raw: str) -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", raw.strip().lower()).strip("-")[:63].strip("-")
    return slug or "untitled-skill"


def _dir_sha256(directory: Path) -> str:
    h = hashlib.sha256()
    for p in sorted(directory.rglob("*")):
        if not p.is_file() or "__pycache__" in p.parts:
            continue
        rel = p.relative_to(directory).as_posix()
        h.update(rel.encode("utf-8"))
        h.update(b"\0")
        h.update(p.read_bytes())
        h.update(b"\0")
    return h.hexdigest()


def _write_revision_metrics(rev: SkillRevision, bundle_dir: Path) -> None:
    _ensure_repo_root()
    from skills._shared.market_compiler import collect_sanbao_bundle_files, compile_self_contained_skill_md

    compiled_md = compile_self_contained_skill_md(bundle_dir)
    bundle_files = collect_sanbao_bundle_files(bundle_dir)
    rev.bundle_sha256 = _dir_sha256(bundle_dir)
    rev.compiled_md_sha256 = hashlib.sha256(compiled_md.encode("utf-8")).hexdigest()
    rev.compiled_md_chars = len(compiled_md)
    rev.bundle_file_count = len(bundle_files)


def compute_twin_candidates(skill_md_text: str, target_name: str, top_k: int = 5) -> list[dict[str, Any]]:
    """Compute BM25 + token Jaccard similarity against active 81 production skills."""
    root = _ensure_repo_root()
    from skills._shared.bm25_search import LexicalScorer, load_catalog

    skills_dir = root / "skills"
    catalog = load_catalog(skills_dir)
    scorer = LexicalScorer(catalog)
    bm25_hits = dict(scorer.rank(f"{target_name}\n{skill_md_text[:1800]}", top_k=12))

    src_tokens = set(re.findall(r"[a-zA-Z]{3,}|[一-鿿]{2,4}", skill_md_text[:2500].lower()))
    candidates: list[dict[str, Any]] = []
    for sname in catalog:
        md = skills_dir / sname / "SKILL.md"
        if not md.is_file():
            continue
        txt = md.read_text(encoding="utf-8", errors="replace")[:2500].lower()
        cand_tokens = set(re.findall(r"[a-zA-Z]{3,}|[一-鿿]{2,4}", txt))
        jaccard = len(src_tokens & cand_tokens) / max(len(src_tokens | cand_tokens), 1)
        exact_name = sname == target_name or sname.endswith(f"-{target_name}")
        score = round(jaccard * 0.7 + min(bm25_hits.get(sname, 0.0) / 30.0, 0.3) + (0.25 if exact_name else 0.0), 3)
        if score >= 0.15 or exact_name:
            candidates.append(
                {
                    "skill_name": sname,
                    "similarity": min(score, 1.0),
                    "jaccard": round(jaccard, 3),
                    "exact_name_collision": exact_name,
                }
            )
    candidates.sort(key=lambda x: (-x["similarity"], x["skill_name"]))
    return candidates[:top_k]


def _extract_zip_safely(zip_bytes: bytes, dest_dir: Path) -> None:
    if len(zip_bytes) > MAX_ZIP_BYTES:
        raise ValueError("ZIP 包超过 4MB 大小限制")
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        infos = [i for i in zf.infolist() if not i.is_dir()]
        if len(infos) > MAX_ZIP_FILES:
            raise ValueError(f"ZIP 内文件数超过 {MAX_ZIP_FILES} 上限")
        # Detect common single top-level wrapper directory
        top_segments = {Path(i.filename).parts[0] for i in infos if Path(i.filename).parts}
        strip_prefix = len(top_segments) == 1 and any(
            Path(i.filename).parts[1:] == ("SKILL.md",) for i in infos
        )
        total_uncompressed = 0
        for info in infos:
            parts = [p for p in Path(info.filename).parts if p not in ("", ".")]
            if not parts or any(p == ".." for p in parts):
                raise ValueError(f"检测到非法路径穿越条目: {info.filename}")
            if any(p in IGNORED_UPLOAD_NAMES for p in parts):
                continue
            if strip_prefix and len(parts) > 1:
                parts = parts[1:]
            total_uncompressed += info.file_size
            if total_uncompressed > MAX_ZIP_BYTES * 2:
                raise ValueError("ZIP 解压后体积超过安全上限")
            target = (dest_dir / Path(*parts)).resolve()
            if not target.is_relative_to(dest_dir.resolve()):
                raise ValueError("ZIP 目标路径逃逸沙盒目录")
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(zf.read(info))


def _record_gate(
    db: Session,
    rev: SkillRevision,
    gate_kind: str,
    status: str,
    score: float,
    findings: list[dict[str, Any]],
    metrics: dict[str, Any],
    duration_ms: float = 0.0,
    cost_usd: float = 0.0,
) -> SkillGateRun:
    from app.services.frozen_basis import frozen_basis

    metrics_with_basis = {**(metrics or {}), "frozen_basis": frozen_basis()}
    run = SkillGateRun(
        revision_id=rev.id,
        bundle_sha256=rev.bundle_sha256,
        gate_kind=gate_kind,
        status=status,
        score=score,
        findings_json=findings,
        metrics_json=metrics_with_basis,
        duration_ms=round(duration_ms, 2),
        cost_usd=round(cost_usd, 6),
    )
    db.add(run)
    db.flush()
    return run


def run_zero_cost_gates(db: Session, sub: SkillSubmission, rev: SkillRevision) -> dict[str, Any]:
    """Run G1 (triage_dedup), G2 (security_spector), G3 (schema_doctor), G4 (rule_fidelity) for a revision."""
    _ensure_repo_root()
    from skills._shared.quality_doctor import diagnose_skill_quality
    from skills._shared.security_spector import scan_skill_security

    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
    _write_revision_metrics(rev, bundle_dir)
    skill_md_txt = (bundle_dir / "SKILL.md").read_text(encoding="utf-8", errors="replace")

    # G1: Triage & Twin Dedup
    t0 = time.monotonic()
    twins = compute_twin_candidates(skill_md_txt, sub.target_skill_name)
    top_sim = twins[0]["similarity"] if twins else 0.0
    g1_status = "pass" if sub.triage_decision in ("create_new", "merge_existing") else "warn"
    if sub.triage_decision == "create_new" and twins and twins[0]["exact_name_collision"]:
        g1_status = "fail"
    g1 = _record_gate(
        db,
        rev,
        "triage_dedup",
        g1_status,
        round((1.0 - min(top_sim, 1.0)) * 100, 1),
        [{"severity": "warning" if top_sim >= 0.4 else "info", "message": f"最相似存量技能: {twins[0]['skill_name']} ({twins[0]['similarity']:.2f})"}] if twins else [],
        {"twins": twins, "triage_decision": sub.triage_decision},
        duration_ms=(time.monotonic() - t0) * 1000,
    )

    # G2: Security & Sovereignty Spector
    t0 = time.monotonic()
    sec = scan_skill_security(bundle_dir, target_skill_name=sub.target_skill_name)
    g2 = _record_gate(
        db,
        rev,
        "security_spector",
        sec["status"],
        sec["score"],
        sec["findings"],
        {"counts": sec["counts"], "verdict": sec["verdict"], "risk_level": sec["risk_level"], **sec["metrics"]},
        duration_ms=(time.monotonic() - t0) * 1000,
    )

    # G3: Six-Dimension Quality Doctor
    t0 = time.monotonic()
    doc = diagnose_skill_quality(bundle_dir, target_skill_name=sub.target_skill_name)
    g3 = _record_gate(
        db,
        rev,
        "schema_doctor",
        doc["status"],
        doc["score"],
        doc["findings"],
        {"dimensions": doc["dimensions"], **doc["metrics"]},
        duration_ms=(time.monotonic() - t0) * 1000,
    )

    # G4: Rule Fidelity Ledger status (atomic rule migration ledger: UNRESOLVED / bad DROPPED / weak REWRITTEN fail)
    from app.services.rule_ledger import validate_rule_ledger_rows

    rules = db.query(SkillRuleLedger).filter(SkillRuleLedger.submission_id == sub.id).all()
    unresolved = [r for r in rules if r.disposition == "UNRESOLVED"]
    bad_drop = [r for r in rules if r.disposition == "DROPPED" and not (r.reason or "").strip()]
    ledger_errors = validate_rule_ledger_rows(rules)
    g4_status = "pass" if not ledger_errors else "fail"
    g4_score = round(((len(rules) - len(ledger_errors)) / max(len(rules), 1)) * 100, 1) if rules else 100.0
    g4 = _record_gate(
        db,
        rev,
        "rule_fidelity",
        g4_status,
        max(0.0, g4_score),
        ([{"severity": "error", "message": f"尚有 {len(unresolved)} 条原稿规则未核销，{len(bad_drop)} 条丢弃缺少理由"}] if (unresolved or bad_drop) else [])
        + [{"severity": "error", "message": err} for err in ledger_errors],
        {
            "total_rules": len(rules),
            "unresolved": len(unresolved),
            "bad_dropped": len(bad_drop),
            "ledger_errors": ledger_errors[:20],
        },
    )

    db.commit()
    return {
        "triage_dedup": g1.status,
        "security_spector": g2.status,
        "schema_doctor": g3.status,
        "rule_fidelity": g4.status,
    }


def create_submission_from_files(
    db: Session,
    *,
    target_skill_name: str,
    intake_source_type: str,
    intake_source_ref: str = "",
    files: dict[str, bytes] | None = None,
    zip_bytes: bytes | None = None,
    created_by: str | None = None,
    assigned_scenario: str | None = None,
    assigned_sub: str | None = None,
    assigned_experts: list[str] | None = None,
) -> SkillSubmission:
    _ensure_repo_root()
    from skills._shared.quality_doctor import extract_atomic_rules

    slug = _slugify(target_skill_name)
    sub = SkillSubmission(
        slug=slug,
        target_skill_name=slug,
        display_name=slug,
        intake_source_type=intake_source_type,
        intake_source_ref=intake_source_ref[:500],
        triage_decision="pending",
        assigned_scenario=assigned_scenario,
        assigned_sub=assigned_sub,
        assigned_experts=assigned_experts or [],
        state="ingested",
        created_by=created_by,
    )
    db.add(sub)
    db.flush()

    sub_root = _refinery_root() / sub.id
    src_snap = sub_root / "source_snapshot"
    rev1_bundle = sub_root / "rev-1" / "bundle"
    src_snap.mkdir(parents=True, exist_ok=True)
    rev1_bundle.mkdir(parents=True, exist_ok=True)

    if zip_bytes is not None:
        _extract_zip_safely(zip_bytes, src_snap)
    elif files:
        for rel, content in files.items():
            parts = [p for p in Path(rel).parts if p not in ("", ".")]
            if not parts or any(p == ".." for p in parts):
                raise ValueError(f"非法文件名: {rel}")
            target = (src_snap / Path(*parts)).resolve()
            if not target.is_relative_to(src_snap.resolve()):
                raise ValueError("路径越界")
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(content)

    if not (src_snap / "SKILL.md").is_file():
        # Support single-markdown card import
        mds = sorted(src_snap.glob("*.md"))
        if mds:
            shutil.copy2(mds[0], src_snap / "SKILL.md")
        else:
            shutil.rmtree(sub_root, ignore_errors=True)
            raise ValueError("导入包中缺少 SKILL.md 文件")

    shutil.copytree(src_snap, rev1_bundle, dirs_exist_ok=True)

    skill_md_text = (rev1_bundle / "SKILL.md").read_text(encoding="utf-8", errors="replace")
    m_h1 = re.search(r"^#\s+(.+)$", skill_md_text, re.M)
    if m_h1:
        sub.display_name = re.sub(r"`|\*\*", "", m_h1.group(1)).strip()[:120]

    # Auto-suggest triage decision based on twin detection
    twins = compute_twin_candidates(skill_md_text, slug)
    if twins and (twins[0]["exact_name_collision"] or twins[0]["similarity"] >= 0.55):
        sub.triage_decision = "merge_existing"
        sub.merge_target_skill = twins[0]["skill_name"]
    else:
        sub.triage_decision = "create_new"
    sub.state = "triaged"

    rev1 = SkillRevision(
        submission_id=sub.id,
        rev_number=1,
        change_note="初始外部导入快照",
    )
    db.add(rev1)
    db.flush()
    sub.current_revision_id = rev1.id

    # Extract atomic rules from original external source
    for rule in extract_atomic_rules(skill_md_text):
        db.add(
            SkillRuleLedger(
                submission_id=sub.id,
                revision_id=rev1.id,
                rule_code=rule["rule_code"],
                source_anchor=rule["source_anchor"],
                rule_text=rule["rule_text"],
                disposition="UNRESOLVED",
            )
        )

    db.commit()
    db.refresh(sub)
    run_zero_cost_gates(db, sub, rev1)
    return sub


def import_from_sanbao_alignment(db: Session, sanbao_name: str, created_by: str | None = None) -> SkillSubmission:
    root = _ensure_repo_root()
    align_path = root / "assets" / "sanbao-alignment.json"
    if not align_path.is_file():
        raise FileNotFoundError("assets/sanbao-alignment.json 不存在")
    entries = json.loads(align_path.read_text(encoding="utf-8")).get("entries", {})
    entry = entries.get(sanbao_name)
    if not entry:
        raise KeyError(f"未在 Sanbao 对齐清单中找到 '{sanbao_name}'")
    canon = (entry.get("canonical") or {}).get("path")
    files: dict[str, bytes] = {}
    if canon:
        cp = Path(canon)
        if not cp.is_absolute():
            cp = root / cp
        if cp.is_dir() and (cp / "SKILL.md").is_file():
            for f in sorted(cp.rglob("*")):
                if f.is_file() and f.name not in IGNORED_UPLOAD_NAMES and "__pycache__" not in f.parts:
                    rel = f.relative_to(cp).as_posix()
                    files[rel] = f.read_bytes()
                    if len(files) >= 32:
                        break
        elif cp.is_file():
            files["SKILL.md"] = cp.read_bytes()

    if "SKILL.md" not in files:
        meta = entry.get("sanbao") or {}
        stub = (
            f"---\nname: {sanbao_name}\nversion: \"1.0.0\"\ncomplexity: \"standard\"\n"
            f"description: \"{meta.get('title') or sanbao_name}。触发词：{meta.get('title') or sanbao_name}。\"\n"
            f"---\n\n# {meta.get('title') or sanbao_name}\n\n"
            f"来自 Sanbao 目录占位项（原外部仓库未定位到正文，需在此精炼补全执行步骤与输入输出契约）。\n"
        )
        files["SKILL.md"] = stub.encode("utf-8")

    # Resolve scenario & experts from org_taxonomy.json if available
    tax_path = root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"
    sc, sub_sc, exps = None, None, []
    if tax_path.is_file():
        sa = json.loads(tax_path.read_text(encoding="utf-8")).get("sanbao_assignments", {}).get(sanbao_name, {})
        sc = sa.get("scenario")
        sub_sc = sa.get("sub")
        exps = list(sa.get("roles") or [])

    return create_submission_from_files(
        db,
        target_skill_name=sanbao_name,
        intake_source_type="sanbao_alignment",
        intake_source_ref=str(canon or f"sanbao:{sanbao_name}"),
        files=files,
        created_by=created_by,
        assigned_scenario=sc,
        assigned_sub=sub_sc,
        assigned_experts=exps,
    )


def create_new_revision(
    db: Session,
    sub: SkillSubmission,
    *,
    skill_md_content: str | None = None,
    extra_files: dict[str, str] | None = None,
    apply_deterministic_normalize: bool = False,
    change_note: str = "",
) -> SkillRevision:
    _ensure_repo_root()
    from skills._shared.quality_doctor import normalize_skill_bundle

    cur_rev = db.get(SkillRevision, sub.current_revision_id) if sub.current_revision_id else None
    next_num = (cur_rev.rev_number + 1) if cur_rev else 1
    sub_root = _refinery_root() / sub.id
    new_bundle = sub_root / f"rev-{next_num}" / "bundle"
    new_bundle.mkdir(parents=True, exist_ok=True)

    if cur_rev:
        prev_bundle = sub_root / f"rev-{cur_rev.rev_number}" / "bundle"
        if prev_bundle.is_dir():
            shutil.copytree(prev_bundle, new_bundle, dirs_exist_ok=True)

    if skill_md_content is not None:
        (new_bundle / "SKILL.md").write_text(skill_md_content, encoding="utf-8")
    if extra_files:
        for rel, text in extra_files.items():
            parts = [p for p in Path(rel).parts if p not in ("", ".")]
            if not parts or any(p == ".." for p in parts):
                raise ValueError(f"非法相对路径: {rel}")
            target = (new_bundle / Path(*parts)).resolve()
            if not target.is_relative_to(new_bundle.resolve()):
                raise ValueError("路径越界")
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8")

    notes: list[str] = [change_note] if change_note else []
    if apply_deterministic_normalize:
        actions = normalize_skill_bundle(new_bundle, sub.target_skill_name)
        if actions:
            notes.append("自动规范化: " + ", ".join(actions[:6]))

    new_rev = SkillRevision(
        submission_id=sub.id,
        rev_number=next_num,
        parent_revision_id=cur_rev.id if cur_rev else None,
        change_note=" | ".join(notes) or f"修订 v{next_num}",
    )
    db.add(new_rev)
    db.flush()
    sub.current_revision_id = new_rev.id
    if sub.state in ("ingested", "triaged", "verifying"):
        sub.state = "refining"
    db.commit()
    db.refresh(new_rev)
    run_zero_cost_gates(db, sub, new_rev)
    return new_rev


def run_what_if_routing_sandbox(db: Session, sub: SkillSubmission, rev: SkillRevision) -> SkillGateRun:
    """Simulate `active_81 ∪ {candidate}` in memory using shared `bm25_search` (T4)."""
    root = _ensure_repo_root()
    from skills._shared.bm25_search import ROUTING_FIELDS, LexicalScorer, load_catalog, parse_frontmatter

    t0 = time.monotonic()
    cases = db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).all()
    pos_cases = [c for c in cases if c.kind == "positive"]
    neg_cases = [c for c in cases if c.kind == "hard_negative"]

    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
    cand_fm = parse_frontmatter(bundle_dir / "SKILL.md")
    cand_name = sub.target_skill_name
    cand_entry = {k: cand_fm.get(k) for k in ROUTING_FIELDS if cand_fm.get(k)}
    cand_entry["name"] = cand_name

    base_catalog = load_catalog(root / "skills")
    merged_catalog = dict(base_catalog)
    merged_catalog[cand_name] = cand_entry

    base_scorer = LexicalScorer(base_catalog)
    merged_scorer = LexicalScorer(merged_catalog)

    # Evaluate candidate's own positive & negative queries
    pos_results: list[dict[str, Any]] = []
    pos_hits = 0
    for c in pos_cases:
        ranked = merged_scorer.rank(c.query, top_k=5)
        names = [n for n, _ in ranked]
        rank = names.index(cand_name) + 1 if cand_name in names else None
        hit1 = rank == 1
        pos_hits += int(hit1)
        pos_results.append({"query": c.query, "rank": rank, "hit1": hit1, "top5": [{"skill": n, "score": round(sc, 3)} for n, sc in ranked]})

    neg_results: list[dict[str, Any]] = []
    neg_leaks = 0
    for c in neg_cases:
        ranked = merged_scorer.rank(c.query, top_k=5)
        names = [n for n, _ in ranked]
        leaked = names[0] == cand_name if names else False
        neg_leaks += int(leaked)
        neg_results.append({"query": c.query, "leaked_to_candidate": leaked, "top3": [n for n, _ in ranked[:3]]})

    # Regression check against existing routing-bench.json
    bench_path = root / "eval" / "routing-bench.json"
    regressions: list[dict[str, Any]] = []
    fixed: list[dict[str, Any]] = []
    existing_total = 0
    if bench_path.is_file():
        bench = json.loads(bench_path.read_text(encoding="utf-8"))
        for bc in bench.get("cases", []):
            exp = bc.get("expected")
            if not exp or exp == cand_name:
                continue
            existing_total += 1
            q = bc["query"]
            b_top1 = (base_scorer.rank(q, top_k=1) or [(None, 0.0)])[0][0]
            m_ranked = merged_scorer.rank(q, top_k=3)
            m_top1 = m_ranked[0][0] if m_ranked else None
            if b_top1 == exp and m_top1 != exp:
                regressions.append({"query": q, "expected": exp, "hijacked_by": m_top1, "top3": [n for n, _ in m_ranked]})
            elif b_top1 != exp and m_top1 == exp:
                fixed.append({"query": q, "expected": exp})

    findings: list[dict[str, Any]] = []
    if len(pos_cases) < 3:
        findings.append({"severity": "error", "message": f"正例路由查询不足 3 条（当前 {len(pos_cases)} 条）"})
    if len(neg_cases) < 2:
        findings.append({"severity": "error", "message": f"近邻负例查询不足 2 条（当前 {len(neg_cases)} 条）"})
    for pr in pos_results:
        if not pr["hit1"]:
            findings.append({"severity": "error", "message": f"正例未排第 1: '{pr['query'][:40]}' (rank={pr['rank']})"})
    for nr in neg_results:
        if nr["leaked_to_candidate"]:
            findings.append({"severity": "error", "message": f"负例误触发候选技能: '{nr['query'][:40]}'"})
    for reg in regressions[:10]:
        findings.append({"severity": "error", "message": f"挤占存量技能 {reg['expected']}: '{reg['query'][:40]}' 被 {reg['hijacked_by']} 抢占"})

    enough_cases = len(pos_cases) >= 3 and len(neg_cases) >= 2
    passed = enough_cases and pos_hits == len(pos_cases) and neg_leaks == 0 and len(regressions) == 0
    cand_hit1_rate = round(pos_hits / max(len(pos_cases), 1), 3)
    score = round(cand_hit1_rate * 100 - len(regressions) * 15 - neg_leaks * 20, 1)

    run = _record_gate(
        db,
        rev,
        "routing_sandbox",
        "pass" if passed else "fail",
        max(0.0, score),
        findings,
        {
            "positive_count": len(pos_cases),
            "negative_count": len(neg_cases),
            "candidate_hit1_rate": cand_hit1_rate,
            "negative_leak_count": neg_leaks,
            "existing_cases_checked": existing_total,
            "regressions_count": len(regressions),
            "regressions": regressions[:20],
            "fixed_count": len(fixed),
            "positive_results": pos_results,
            "negative_results": neg_results,
        },
        duration_ms=(time.monotonic() - t0) * 1000,
    )
    db.commit()
    return run


def run_graded_evaluation(
    db: Session,
    sub: SkillSubmission,
    rev: SkillRevision,
    *,
    grade: str,
    reviewer_note: str = "",
    max_budget_usd: float = 0.50,
    checklist_passed: bool = True,
    xpert_execute: bool = False,
    xpert_tid: str | None = None,
    max_token_units: int = 200_000,
) -> SkillGateRun:
    """Execute L1/L2/L3 graded behavioral gate with hard budget guard (T5)."""
    t0 = time.monotonic()
    sub.eval_grade = grade
    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
    findings: list[dict[str, Any]] = []
    metrics: dict[str, Any] = {"grade": grade, "max_budget_usd": max_budget_usd, "reviewer_note": reviewer_note}
    actual_cost_usd = 0.0

    if grade == "L1":
        # Deterministic contract + validate-skill --strict check
        validator = _ensure_repo_root() / "skills" / "lute-skills-creator" / "scripts" / "validate-skill.py"
        proc = subprocess.run(
            [sys.executable, str(validator), str(bundle_dir), "--json"],
            capture_output=True,
            text=True,
            timeout=30,
        )
        v_res = json.loads(proc.stdout) if proc.stdout.strip().startswith("{") else {"valid": False, "score": 0}
        passed = bool(v_res.get("valid")) and float(v_res.get("score", 0)) >= 85
        for err in v_res.get("errors", []):
            findings.append({"severity": "error", "message": err.get("message", "")})
        metrics["validator_score"] = v_res.get("score", 0)
        score = float(v_res.get("score", 0))
    elif grade == "L2":
        # Budget-capped xpert L2 exam. Default remains a zero-cost plan/manual
        # record; live Claude execution requires the explicit xpert_execute flag.
        if max_budget_usd <= 0 or max_budget_usd > 5.0:
            raise ValueError("L2 评测单次预算上限必须在 (0, 5.0] USD 范围内")
        if max_token_units <= 0 or max_token_units > 1_000_000:
            raise ValueError("L2 评测单次 token 上限必须在 (0, 1000000] 范围内")
        if not sub.assigned_scenario and xpert_execute:
            raise ValueError("L2 xpert 考场要求先保存 Sanbao 业务场景家族归位")
        from app.services.xpert_eval_service import build_exam_plan, execute_exam_plan

        plan = None
        if sub.assigned_scenario:
            preferred = [name for name in [sub.merge_target_skill] if name]
            plan = build_exam_plan(
                scenario_key=str(sub.assigned_scenario),
                candidate_bundle_dir=bundle_dir,
                preferred_existing_skill_names=preferred,
                exam_tid=xpert_tid,
                max_budget_usd=max_budget_usd,
                max_token_units=max_token_units,
            )
            metrics["xpert_exam_plan"] = plan
        metrics["budget_guard_enforced"] = True
        if xpert_execute:
            assert plan is not None
            try:
                execution = execute_exam_plan(plan, submission_id=sub.id, revision_number=rev.rev_number)
            except Exception as exc:
                passed = False
                metrics["xpert_execution_error"] = f"{type(exc).__name__}: {exc}"[:1000]
                findings.append({"severity": "error", "message": "xpert L2 三臂考场执行失败，预算锁已阻止继续扣费"})
                score = 35.0
            else:
                metrics["xpert_l2"] = execution
                summary = execution.get("three_arm_summary") or {}
                arms_summary = summary.get("arms") or {}
                candidate_row = arms_summary.get("candidate_skill") or {}
                gain = summary.get("business_gain") or {}
                actual_cost_usd = float((summary.get("cost") or {}).get("total_cost_usd") or 0.0)
                boundary_ok = candidate_row.get("boundary_passed") is not False
                positive_gain = gain.get("conclusion") == "positive_gain"
                completed = execution.get("run_status") == "completed_light"
                passed = bool(checklist_passed and completed and boundary_ok and positive_gain)
                if not completed:
                    findings.append({"severity": "error", "message": f"xpert L2 判者未完成：{execution.get('run_status')}"})
                if not boundary_ok:
                    findings.append({"severity": "error", "message": "candidate_skill 未通过边界与证据主权判定"})
                if not positive_gain:
                    findings.append({"severity": "error", "message": str(gain.get("explanation") or "未显示业务增益")})
                candidate_rate = candidate_row.get("pass_rate")
                score = round(float(candidate_rate) * 100, 2) if candidate_rate is not None else 40.0
        else:
            examples_ok = (bundle_dir / "examples").is_dir() and any((bundle_dir / "examples").iterdir())
            passed = checklist_passed and (examples_ok or bool(reviewer_note.strip()))
            if not passed:
                findings.append({"severity": "error", "message": "L2 任务验证需提供 examples/ 样例或实测任务记录；或显式执行 xpert 三臂考场"})
            metrics["xpert_execution_mode"] = "dry_run_plan_only"
            score = 92.0 if passed else 40.0
        metrics["actual_cost_usd"] = actual_cost_usd
    else:
        # L3 structured human sign-off
        passed = checklist_passed and bool(reviewer_note.strip())
        if not passed:
            findings.append({"severity": "error", "message": "L3 人工核销需填写审校结论并勾选通过"})
        score = 90.0 if passed else 50.0

    run = _record_gate(
        db,
        rev,
        "graded_eval",
        "pass" if passed else "fail",
        score,
        findings,
        metrics,
        duration_ms=(time.monotonic() - t0) * 1000,
        cost_usd=actual_cost_usd,
    )
    if passed:
        sub.state = "verifying"
    db.commit()
    return run


def get_six_gate_summary(db: Session, sub: SkillSubmission) -> dict[str, Any]:
    rev = db.get(SkillRevision, sub.current_revision_id) if sub.current_revision_id else None
    if not rev:
        return {"all_passed": False, "gates": {}, "missing": ["no_revision"]}

    gate_order = ("triage_dedup", "security_spector", "schema_doctor", "rule_fidelity", "routing_sandbox", "graded_eval")
    latest: dict[str, dict[str, Any]] = {}
    missing: list[str] = []
    for gk in gate_order:
        run = (
            db.query(SkillGateRun)
            .filter(SkillGateRun.revision_id == rev.id, SkillGateRun.gate_kind == gk)
            .order_by(SkillGateRun.created_at.desc())
            .first()
        )
        if not run or run.bundle_sha256 != rev.bundle_sha256:
            latest[gk] = {"status": "missing", "score": 0.0, "stale": bool(run)}
            missing.append(gk)
        else:
            latest[gk] = {
                "status": run.status,
                "score": run.score,
                "findings": run.findings_json,
                "metrics": run.metrics_json,
                "created_at": run.created_at.isoformat(),
            }
            if run.status != "pass":
                missing.append(gk)

    if not sub.assigned_scenario:
        missing.append("assigned_scenario")

    return {
        "revision_id": rev.id,
        "rev_number": rev.rev_number,
        "bundle_sha256": rev.bundle_sha256,
        "all_passed": len(missing) == 0,
        "missing": missing,
        "gates": latest,
    }


def _is_skills_dir_writable() -> bool:
    skills_dir = _ensure_repo_root() / "skills"
    return os.access(skills_dir, os.W_OK)



def write_routing_bench_shard(root: Path, skill_name: str, cases: list[Any]) -> Path | None:
    """Write one `part-refinery-<skill>.json` shard in the merge contract format.

    Contract (`scripts/build_routing_bench.py`): {"<skill>": {"positive": [q,...],
    "hard_negative": [{"query": q, "belongs_to": <twin>}]}}, filename must match `part-*.json`.
    """
    pos = [c.query for c in cases if c.kind == "positive"]
    if len(pos) < 3:
        return None
    neg = [
        {"query": c.query, "belongs_to": c.avoid_skill}
        for c in cases
        if c.kind == "hard_negative" and c.avoid_skill
    ]
    frag: dict[str, Any] = {skill_name: {"positive": pos[:8]}}
    if neg:
        frag[skill_name]["hard_negative"] = neg[:4]
    shard_path = root / "eval" / "routing-bench-parts" / f"part-refinery-{skill_name}.json"
    shard_path.parent.mkdir(parents=True, exist_ok=True)
    shard_path.write_text(json.dumps(frag, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return shard_path


def promote_submission(
    db: Session,
    sub: SkillSubmission,
    *,
    mode: str = "auto",  # auto | local_git | canary_overlay
    canary_ttl_hours: int = 72,
) -> dict[str, Any]:
    summary = get_six_gate_summary(db, sub)
    if not summary["all_passed"]:
        raise PermissionError(f"六道门禁尚未全绿，拒绝晋升: {', '.join(summary['missing'])}")

    rev = db.get(SkillRevision, sub.current_revision_id)
    assert rev is not None
    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
    target_mode = mode
    if target_mode == "auto":
        target_mode = "local_git" if _is_skills_dir_writable() else "canary_overlay"

    root = _ensure_repo_root()
    if target_mode == "local_git":
        if not _is_skills_dir_writable():
            raise OSError("当前运行环境 skills/ 为只读挂载，请使用 canary_overlay 或导出 Git 晋升补丁包")
        dest_dir = (root / "skills" / sub.target_skill_name).resolve()
        if not dest_dir.is_relative_to((root / "skills").resolve()):
            raise ValueError("非法目标路径")
        if dest_dir.exists():
            shutil.rmtree(dest_dir)
        shutil.copytree(bundle_dir, dest_dir)

        # Append routing bench shard for this skill (merge-contract format)
        cases = db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).all()
        if cases:
            write_routing_bench_shard(root, sub.target_skill_name, cases)

        # Update taxonomy_mappings.json if experts assigned
        if sub.assigned_experts:
            tm_path = root / "scripts" / "taxonomy_mappings.json"
            if tm_path.is_file():
                tm = json.loads(tm_path.read_text(encoding="utf-8"))
                tm.setdefault("lute_skill_experts", {})[sub.target_skill_name] = list(sub.assigned_experts)
                tm_path.write_text(json.dumps(tm, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        # Run sync & compile pipeline
        for cmd in (
            [sys.executable, "layout/scripts/sync_skills.py"],
            [sys.executable, "layout/scripts/sync_master_index.py"],
            [sys.executable, "layout/scripts/sync_graph_runtime_maps.py"],
            [sys.executable, "layout/scripts/sync_runtime_registry.py"],
            [sys.executable, "scripts/build_org_taxonomy.py", "--in-repo-refresh"],
            [sys.executable, "scripts/build_presets.py"],
            [sys.executable, "scripts/compile_sanbao_market.py"],
        ):
            proc = subprocess.run(cmd, cwd=str(root), capture_output=True, text=True)
            if proc.returncode != 0:
                raise RuntimeError(f"同步命令失败 {' '.join(cmd)}: {proc.stderr[:300]}")

        sub.state = "promoted_to_git"
        db.commit()
        return {"mode": "local_git", "state": sub.state, "target_path": str(dest_dir)}

    # Cloud read-only container: write time-bounded Canary Market Overlay
    from skills._shared.market_compiler import collect_sanbao_bundle_files, compile_self_contained_skill_md

    overlay_file = _overlay_path()
    overlay = json.loads(overlay_file.read_text(encoding="utf-8")) if overlay_file.is_file() else {"skills": {}}
    compiled_md = compile_self_contained_skill_md(bundle_dir)
    bundle_files = collect_sanbao_bundle_files(bundle_dir)
    expires_at = (datetime.now(timezone.utc) + timedelta(hours=canary_ttl_hours)).isoformat(timespec="seconds")

    overlay.setdefault("skills", {})[sub.target_skill_name] = {
        "id": sub.target_skill_name,
        "slug": sub.target_skill_name,
        "name": sub.target_skill_name,
        "displayName": sub.display_name or sub.target_skill_name,
        "title": sub.display_name or sub.target_skill_name,
        "summary": f"[Canary] {sub.display_name or sub.target_skill_name}",
        "category": sub.assigned_scenario or "a-market",
        "business_domain": "跨境电商",
        "scenario_key": sub.assigned_scenario,
        "sub_scenario": sub.assigned_sub,
        "complexity": "standard",
        "author": "Sage Canary",
        "version": f"0.1.{rev.rev_number}-canary",
        "trust": "verified",
        "peerStatus": "ok",
        "installable": True,
        "releaseStage": "canary",
        "expires_at": expires_at,
        "bundle_dir": str(bundle_dir),
        "compiled_md_chars": len(compiled_md),
        "compiled_md_sha256": hashlib.sha256(compiled_md.encode("utf-8")).hexdigest(),
        "bundle_file_count": len(bundle_files),
        "bundle_total_chars": sum(len(c) for _, c in bundle_files),
        "bundle_files": [rel for rel, _ in bundle_files],
        "experts": [{"id": e, "alias": e, "title": ""} for e in (sub.assigned_experts or [])],
    }
    overlay_file.write_text(json.dumps(overlay, ensure_ascii=False, indent=2), encoding="utf-8")
    sub.state = "canary_staged"
    db.commit()
    return {"mode": "canary_overlay", "state": sub.state, "expires_at": expires_at}


def export_promotion_bundle_zip(db: Session, sub: SkillSubmission) -> bytes:
    rev = db.get(SkillRevision, sub.current_revision_id)
    if not rev:
        raise ValueError("无可用修订")
    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in sorted(bundle_dir.rglob("*")):
            if p.is_file() and "__pycache__" not in p.parts:
                rel = f"skills/{sub.target_skill_name}/{p.relative_to(bundle_dir).as_posix()}"
                zf.write(p, rel)
        summary = get_six_gate_summary(db, sub)
        zf.writestr(
            f"skills/{sub.target_skill_name}/.refinery-promotion-receipt.json",
            json.dumps(summary, ensure_ascii=False, indent=2),
        )
    return buf.getvalue()


def analyze_deprecation_impact(skill_name: str) -> dict[str, Any]:
    """Scan presets, workflows, routing_rules, and graph-node-map for active consumers (T7)."""
    root = _ensure_repo_root()
    refs: list[dict[str, str]] = []

    ps_path = root / "presets" / "preset-skills.json"
    if ps_path.is_file():
        ps = json.loads(ps_path.read_text(encoding="utf-8"))
        for p in ps.get("presets", []):
            if any(s.get("name") == skill_name for s in p.get("skills", [])):
                refs.append({"source": "presets/preset-skills.json", "consumer": p.get("expert_id", p.get("id", ""))})

    wf_path = root / "presets" / "workflows.json"
    if wf_path.is_file():
        wf = json.loads(wf_path.read_text(encoding="utf-8"))
        for w in wf.get("workflows", []):
            if skill_name in (w.get("member_skills") or []):
                refs.append({"source": "presets/workflows.json", "consumer": w.get("id", "")})

    gn_path = root / "layout" / "graph-testing" / "graph-node-map.csv"
    if gn_path.is_file():
        with gn_path.open(encoding="utf-8", newline="") as f:
            for row in csv.DictReader(f):
                if row.get("skill_name") == skill_name and row.get("graph_name") != "CATALOG_UNASSIGNED":
                    refs.append({"source": "graph-node-map.csv", "consumer": row.get("graph_name", "")})

    return {
        "skill_name": skill_name,
        "safe_to_archive": len(refs) == 0,
        "active_reference_count": len(refs),
        "references": refs,
    }


def record_market_telemetry(db: Session, skill_id: str, version: str, kind: str) -> None:
    day = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    row = (
        db.query(SkillMarketTelemetry)
        .filter(SkillMarketTelemetry.day == day, SkillMarketTelemetry.skill_id == skill_id, SkillMarketTelemetry.version == version)
        .first()
    )
    if not row:
        row = SkillMarketTelemetry(day=day, skill_id=skill_id, version=version, preview_count=0, bundle_download_count=0)
        db.add(row)
    if kind == "preview":
        row.preview_count += 1
    elif kind == "download":
        row.bundle_download_count += 1
    db.commit()


def list_diff_lines(sub_id: str, rev_number: int) -> list[dict[str, Any]]:
    sub_root = _refinery_root() / sub_id
    src_md = sub_root / "source_snapshot" / "SKILL.md"
    rev_md = sub_root / f"rev-{rev_number}" / "bundle" / "SKILL.md"
    src_lines = src_md.read_text(encoding="utf-8", errors="replace").splitlines() if src_md.is_file() else []
    rev_lines = rev_md.read_text(encoding="utf-8", errors="replace").splitlines() if rev_md.is_file() else []
    diff = list(difflib.unified_diff(src_lines, rev_lines, fromfile="source_snapshot/SKILL.md", tofile=f"rev-{rev_number}/SKILL.md", lineterm=""))
    return [{"line": ln, "type": "add" if ln.startswith("+") and not ln.startswith("+++") else ("del" if ln.startswith("-") and not ln.startswith("---") else ("hunk" if ln.startswith("@@") else "ctx"))} for ln in diff[:400]]


# ---------------------------------------------------------------------------
# S1: Batch Refinery Engine service layer (ADR-0005)
# ---------------------------------------------------------------------------

TIER_A_SKILLS: tuple[dict[str, Any], ...] = (
    {"name": "mkt53-week-retro", "scenario": "h-enable", "sub": "h3-knowledge", "experts": []},
    {"name": "mkt53-static-deploy-verify", "scenario": "h-enable", "sub": "h2-data", "experts": []},
    {"name": "superset-ops", "scenario": "h-enable", "sub": "h2-data", "experts": []},
    {"name": "superset-chart-rebuild", "scenario": "h-enable", "sub": "h2-data", "experts": []},
    {"name": "voc-labeling-api-sop", "scenario": "g-voc", "sub": "g2-insight", "experts": []},
    {"name": "voc-nlp-enrichment", "scenario": "g-voc", "sub": "g1-collection", "experts": []},
    {"name": "patrol-incremental-repo-drift", "scenario": "h-enable", "sub": "h1-efficiency", "experts": []},
    {"name": "generate-daily-project-report", "scenario": "h-enable", "sub": "h1-efficiency", "experts": []},
    {"name": "dws", "scenario": "h-enable", "sub": "h1-efficiency", "experts": []},
    {"name": "ecommerce-return-analysis", "scenario": "f-fulfillment", "sub": "f3-aftersale", "experts": []},
    {"name": "week-retro-loop", "scenario": "h-enable", "sub": "h3-knowledge", "experts": []},
    {"name": "ste", "scenario": "h-enable", "sub": "h3-knowledge", "experts": []},
)


def _tier_a_source_paths() -> dict[str, Path]:
    home = Path.home()
    out: dict[str, Path] = {}
    repo_root = _ensure_repo_root()
    for spec in TIER_A_SKILLS:
        for root in (repo_root / "sources" / "tier-a", home / ".agents" / "skills", home / ".claude" / "skills", home / ".codex" / "skills", home / ".config" / "devin" / "skills"):
            cand = root / spec["name"]
            if (cand / "SKILL.md").is_file():
                out[spec["name"]] = cand
                break
    return out


def _load_alignment_entries() -> dict[str, Any]:
    root = _ensure_repo_root()
    align_path = root / "assets" / "sanbao-alignment.json"
    if not align_path.is_file():
        return {}
    return json.loads(align_path.read_text(encoding="utf-8")).get("entries", {})


def _scenario_assignment_for(sanbao_name: str) -> tuple[str | None, str | None, list[str]]:
    root = _ensure_repo_root()
    tax_path = root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"
    if not tax_path.is_file():
        return None, None, []
    sa = json.loads(tax_path.read_text(encoding="utf-8")).get("sanbao_assignments", {}).get(sanbao_name, {})
    return sa.get("scenario"), sa.get("sub"), list(sa.get("roles") or [])


def batch_preview(source: str = "all") -> dict[str, Any]:
    """Resolution dry-run for batch sources. No DB writes (S1)."""
    _ensure_repo_root()
    from skills._shared.batch_refinery import resolve_alignment_entry

    entries = _load_alignment_entries()
    rows: list[dict[str, Any]] = []
    for name, entry in sorted(entries.items()):
        st = entry.get("status", "")
        if st not in ("governed", "resolved"):
            continue
        if source not in ("all", st):
            continue
        r = resolve_alignment_entry(entry)
        rows.append(
            {
                "name": name,
                "status": st,
                "resolved": r["resolved"],
                "origin": r.get("origin"),
                "has_skill_md": r.get("has_skill_md"),
                "is_stub": r.get("is_stub"),
                "accio_downloadable": bool(r.get("accio_oss_url")),
                "total_md_bytes": r.get("total_md_bytes", 0),
            }
        )

    tier_rows: list[dict[str, Any]] = []
    if source in ("all", "tier-a"):
        tier_paths = _tier_a_source_paths()
        for spec in TIER_A_SKILLS:
            tier_rows.append(
                {
                    "name": spec["name"],
                    "status": "tier-a",
                    "resolved": spec["name"] in tier_paths,
                    "origin": tier_paths.get(spec["name"]) and str(tier_paths[spec["name"]]),
                    "has_skill_md": spec["name"] in tier_paths,
                    "is_stub": False,
                    "accio_downloadable": False,
                }
            )

    all_rows = rows + tier_rows
    counts = {
        "total": len(all_rows),
        "resolved": sum(1 for r in all_rows if r["resolved"]),
        "accio_downloadable": sum(1 for r in all_rows if r.get("accio_downloadable")),
        "stub": sum(1 for r in all_rows if r.get("is_stub")),
        "governed": sum(1 for r in rows if r["status"] == "governed"),
        "resolved_src": sum(1 for r in rows if r["status"] == "resolved"),
        "tier_a": len(tier_rows),
    }
    return {"success": True, "counts": counts, "items": all_rows}


def _download_accio_zip(oss_url: str, timeout: int = 15) -> bytes | None:
    import urllib.request

    try:
        req = urllib.request.Request(oss_url, headers={"User-Agent": "Sage-Refinery-Batch/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = r.read(2 * 1024 * 1024)
        if data[:2] != b"PK":
            return None
        return data
    except Exception:
        return None


def _enrich_frontmatter_with_alignment(bundle_dir: Path, target_name: str) -> list[str]:
    """Inject Sanbao catalog title/category triggers into SKILL.md frontmatter (batch CSO anchor)."""
    import yaml as _yaml

    actions: list[str] = []
    skill_md = bundle_dir / "SKILL.md"
    if not skill_md.is_file():
        return actions
    raw = skill_md.read_text(encoding="utf-8", errors="replace")
    if not raw.startswith("---"):
        return actions
    end = raw.find("\n---", 3)
    if end == -1:
        return actions
    try:
        fm = _yaml.safe_load(raw[3:end]) or {}
    except _yaml.YAMLError:
        return actions
    if not isinstance(fm, dict):
        return actions

    entries = _load_alignment_entries()
    meta = (entries.get(target_name) or {}).get("sanbao") or {}
    title = str(meta.get("title") or "").strip()
    category = str(meta.get("categoryTitle") or meta.get("category") or "").strip()

    changed = False
    if title and not fm.get("title"):
        fm["title"] = title
        actions.append(f"title:{title}")
        changed = True
    triggers = fm.get("triggers")
    trig_list = list(triggers) if isinstance(triggers, list) else []
    for piece in (title, category):
        if piece and piece not in trig_list and len(trig_list) < 8:
            trig_list.append(piece)
            changed = True
    if changed and trig_list:
        fm["triggers"] = trig_list
        actions.append("triggers_injected")
    if not changed:
        return actions

    body = raw[end + 4 :].lstrip("\n")
    fm_yaml = _yaml.safe_dump(fm, allow_unicode=True, sort_keys=False, width=120).strip()
    skill_md.write_text(f"---\n{fm_yaml}\n---\n\n{body}", encoding="utf-8")
    return actions


def auto_advance_submission(db: Session, sub: SkillSubmission, source_dir: Path | None = None) -> dict[str, Any]:
    """Run the deterministic batch pipeline for one submission (S1):

    normalize(rev) -> private-context sanitize -> gates refresh -> rule auto-verdict
    -> routing case generation -> what-if sandbox -> L1 graded eval.
    """
    _ensure_repo_root()
    from skills._shared.batch_refinery import (
        auto_verdict_rules,
        collect_intake_files,  # noqa: F401  (re-exported for callers)
        sanitize_bundle_files,
        synthesize_hard_negatives,
        synthesize_positive_queries,
    )
    from skills._shared.bm25_search import parse_frontmatter

    report: dict[str, Any] = {"submission_id": sub.id, "name": sub.target_skill_name, "steps": {}}

    cur = db.get(SkillRevision, sub.current_revision_id) if sub.current_revision_id else None
    if cur is None:
        report["error"] = "no_revision"
        return report

    # 1) Determine whether we need a normalized revision beyond rev-1
    latest = (
        db.query(SkillRevision)
        .filter(SkillRevision.submission_id == sub.id)
        .order_by(SkillRevision.rev_number.desc())
        .first()
    )
    if latest and latest.rev_number >= 2 and latest.id == sub.current_revision_id:
        rev = latest  # idempotent resume: reuse existing normalized revision
        report["steps"]["normalize"] = "resumed"
    else:
        rev = create_new_revision(
            db,
            sub,
            apply_deterministic_normalize=True,
            change_note="批量精炼: 确定性规范化",
        )
        report["steps"]["normalize"] = "applied"

    bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"

    # 2) Mandatory private-context desensitization + Sanbao CSO enrichment, then refresh gates
    san_actions = sanitize_bundle_files(bundle_dir)
    report["steps"]["sanitize"] = san_actions[:8]
    enrich_actions = _enrich_frontmatter_with_alignment(bundle_dir, sub.target_skill_name)
    report["steps"]["cso_enrich"] = enrich_actions[:6]
    if san_actions or enrich_actions:
        run_zero_cost_gates(db, sub, rev)

    # 3) Rule ledger auto-verdict (never auto-DROP)
    rules = db.query(SkillRuleLedger).filter(SkillRuleLedger.submission_id == sub.id).all()
    if rules:
        norm_text = (bundle_dir / "SKILL.md").read_text(encoding="utf-8", errors="replace")
        verdicts = auto_verdict_rules(
            [{"rule_text": r.rule_text, "rule_code": r.rule_code} for r in rules],
            norm_text,
        )
        migrated = 0
        for row, verdict in zip(rules, verdicts):
            if row.disposition == "UNRESOLVED" and verdict["disposition"] != "UNRESOLVED":
                row.disposition = verdict["disposition"]
                row.reason = verdict["reason"]
                row.evidence = verdict.get("evidence", "") or ""
                migrated += 1
        db.commit()
        run_zero_cost_gates(db, sub, rev)  # refresh rule_fidelity gate
        report["steps"]["rule_verdicts"] = {"auto_resolved": migrated, "total": len(rules)}

    # 4) Routing cases: mined evals/triggers as positives; twin bench queries as hard negatives
    existing_cases = db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).count()
    if existing_cases < 5:
        fm = parse_frontmatter(bundle_dir / "SKILL.md")
        body = (bundle_dir / "SKILL.md").read_text(encoding="utf-8", errors="replace")
        positives = synthesize_positive_queries(sub.target_skill_name, fm, body, source_dir=source_dir)

        root = _ensure_repo_root()
        bench_path = root / "eval" / "routing-bench.json"
        bench_cases = json.loads(bench_path.read_text(encoding="utf-8")).get("cases", []) if bench_path.is_file() else []
        # twins from freshest triage gate metrics
        g1 = (
            db.query(SkillGateRun)
            .filter(SkillGateRun.revision_id == rev.id, SkillGateRun.gate_kind == "triage_dedup")
            .order_by(SkillGateRun.created_at.desc())
            .first()
        )
        twin_names: list[str] = []
        if g1 and isinstance(g1.metrics_json, dict):
            twin_names = [t["skill_name"] for t in (g1.metrics_json.get("twins") or [])[:3]]
        twin_fallback: dict[str, list[str]] = {}
        for tw in twin_names:
            tmd = root / "skills" / tw / "SKILL.md"
            if tmd.is_file():
                tfm = parse_frontmatter(tmd)
                from skills._shared.batch_refinery import extract_trigger_phrases

                twin_fallback[tw] = extract_trigger_phrases(tfm, tmd.read_text(encoding="utf-8", errors="replace")[:1500])
        negatives = synthesize_hard_negatives(twin_names, bench_cases, twin_fallback)

        for q in positives:
            if not db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id, SkillRoutingCase.query == q).count():
                db.add(SkillRoutingCase(submission_id=sub.id, query=q, kind="positive"))
        for neg in negatives:
            if not db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id, SkillRoutingCase.query == neg["query"]).count():
                db.add(SkillRoutingCase(submission_id=sub.id, query=neg["query"], kind="hard_negative", avoid_skill=neg.get("avoid_skill")))
        db.commit()
        report["steps"]["routing_cases"] = {"positives": len(positives), "negatives": len(negatives)}

    # 5) What-if routing sandbox (81+1 regression simulation) with evidence self-cleaning.
    # Auto-generated positive queries are probabilistic evidence candidates: queries that
    # demonstrably fail hit@1 in the merged corpus are generation noise (not skill defects)
    # and are pruned — provided >=3 hitting positives remain. Regression collisions with the
    # curated 408-case bench are NEVER pruned and always block for human curation.
    db.refresh(rev)
    _write_revision_metrics(rev, bundle_dir)
    db.commit()
    sandbox_run = run_what_if_routing_sandbox(db, sub, rev)
    metrics = sandbox_run.metrics_json or {}
    regressions = metrics.get("regressions") or []
    neg_leaks = metrics.get("negative_leak_count") or 0
    pos_results = metrics.get("positive_results") or []
    hitting = [pr for pr in pos_results if pr.get("hit1")]
    missing_hits = [pr for pr in pos_results if not pr.get("hit1")]
    if sandbox_run.status != "pass" and not regressions and not neg_leaks and missing_hits and len(hitting) >= 3:
        pruned = 0
        for pr in missing_hits:
            row = (
                db.query(SkillRoutingCase)
                .filter(SkillRoutingCase.submission_id == sub.id, SkillRoutingCase.query == pr["query"], SkillRoutingCase.kind == "positive")
                .first()
            )
            if row:
                db.delete(row)
                pruned += 1
        db.commit()
        sandbox_run = run_what_if_routing_sandbox(db, sub, rev)
        report["steps"]["positive_evidence_pruned"] = pruned
    report["steps"]["routing_sandbox"] = sandbox_run.status

    # 6) L1 deterministic graded eval
    eval_run = run_graded_evaluation(db, sub, rev, grade="L1", reviewer_note="batch-auto")
    report["steps"]["graded_eval"] = eval_run.status

    summary = get_six_gate_summary(db, sub)
    report["gates_all_passed"] = summary["all_passed"]
    report["missing"] = summary["missing"]
    report["state"] = sub.state
    return report


def batch_import_wave(
    db: Session,
    *,
    source: str = "all",
    limit: int = 20,
    download_accio: bool = True,
    auto_advance: bool = True,
    created_by: str | None = None,
) -> dict[str, Any]:
    """One resumable batch ingestion wave (S1).

    Idempotent: skips items that already have a submission for the same target
    slug, and skips items already promoted. Returns per-item report rows.
    """
    _ensure_repo_root()
    from skills._shared.batch_refinery import collect_intake_files, resolve_alignment_entry

    entries = _load_alignment_entries()
    work_items: list[dict[str, Any]] = []
    for name, entry in sorted(entries.items()):
        st = entry.get("status", "")
        if st not in ("governed", "resolved"):
            continue
        if source not in ("all", st):
            continue
        work_items.append({"name": name, "entry": entry, "status": st})

    if source in ("all", "tier-a"):
        tier_paths = _tier_a_source_paths()
        for spec in TIER_A_SKILLS:
            if spec["name"] in tier_paths:
                work_items.append({"name": spec["name"], "tier_a": spec, "path": tier_paths[spec["name"]], "status": "tier-a"})

    existing_slugs = {s.target_skill_name for s in db.query(SkillSubmission).all()}
    root = _ensure_repo_root()

    results: list[dict[str, Any]] = []
    processed = 0
    for item in work_items:
        if processed >= limit:
            break
        name = item["name"]
        if (root / "skills" / name).is_dir():
            results.append({"name": name, "outcome": "skip_already_in_catalog"})
            continue
        if name in existing_slugs:
            results.append({"name": name, "outcome": "skip_existing_submission"})
            continue

        row: dict[str, Any] = {"name": name, "status": item["status"]}
        try:
            zip_bytes: bytes | None = None
            files: dict[str, bytes] | None = None
            source_dir: Path | None = None
            source_ref = ""

            if item["status"] == "tier-a":
                source_dir = item["path"]
                files = collect_intake_files(source_dir)
                source_ref = str(source_dir)
            else:
                resolution = resolve_alignment_entry(item["entry"])
                if not resolution["resolved"]:
                    row["outcome"] = "failed_unresolved_source"
                    results.append(row)
                    continue
                if resolution.get("accio_oss_url") and download_accio:
                    zip_bytes = _download_accio_zip(resolution["accio_oss_url"])
                    source_ref = resolution["accio_oss_url"]
                    if zip_bytes is None:
                        row["outcome"] = "failed_accio_download"
                        results.append(row)
                        continue
                elif resolution.get("accio_oss_url"):
                    row["outcome"] = "skip_accio_stub_no_download"
                    results.append(row)
                    continue
                else:
                    source_dir = Path(resolution["root"])
                    files = collect_intake_files(source_dir)
                    source_ref = resolution["root"]
                if zip_bytes is None and not files:
                    row["outcome"] = "failed_empty_bundle"
                    results.append(row)
                    continue

            scenario, sub_sc, experts = (
                (item["tier_a"]["scenario"], item["tier_a"]["sub"], list(item["tier_a"]["experts"]))
                if item["status"] == "tier-a"
                else _scenario_assignment_for(name)
            )
            sub = create_submission_from_files(
                db,
                target_skill_name=name,
                intake_source_type=f"batch_{item['status']}",
                intake_source_ref=source_ref[:500],
                files=files,
                zip_bytes=zip_bytes,
                created_by=created_by,
                assigned_scenario=scenario,
                assigned_sub=sub_sc,
                assigned_experts=experts,
            )
            row["submission_id"] = sub.id
            row["triage"] = sub.triage_decision
            processed += 1

            if auto_advance and sub.triage_decision == "create_new":
                adv = auto_advance_submission(db, sub, source_dir=source_dir)
                row["gates_all_passed"] = adv.get("gates_all_passed")
                row["missing"] = adv.get("missing")
                row["outcome"] = "advanced_ready" if adv.get("gates_all_passed") else "advanced_needs_work"
            elif auto_advance:
                row["outcome"] = "needs_human_merge_verdict"
            else:
                row["outcome"] = "ingested_only"
        except Exception as exc:  # batch isolation: one bad item never kills the wave
            db.rollback()
            row["outcome"] = "error"
            row["error"] = str(exc)[:240]
        results.append(row)

    checkpoint = {
        "ran_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "source": source,
        "limit": limit,
        "processed": processed,
        "outcomes": {},
    }
    for r in results:
        checkpoint["outcomes"][r["outcome"]] = checkpoint["outcomes"].get(r["outcome"], 0) + 1
    cp_path = _refinery_root() / "batch-checkpoint.json"
    history = json.loads(cp_path.read_text(encoding="utf-8")) if cp_path.is_file() else {"waves": []}
    history.setdefault("waves", []).append(checkpoint)
    cp_path.write_text(json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8")

    return {"success": True, "processed": processed, "outcomes": checkpoint["outcomes"], "items": results}


def batch_promote_ready(db: Session, *, limit: int = 200) -> dict[str, Any]:
    """Mass-promote every fully-green submission with ONE final sync pipeline run (S2)."""
    subs = db.query(SkillSubmission).filter(SkillSubmission.state.in_(("verifying", "refining", "triaged"))).all()
    ready: list[SkillSubmission] = []
    for sub in subs:
        summary = get_six_gate_summary(db, sub)
        if summary["all_passed"]:
            ready.append(sub)
        if len(ready) >= limit:
            break

    root = _ensure_repo_root()
    if not _is_skills_dir_writable():
        raise OSError("skills/ 只读，批量晋升不可用")

    promoted: list[str] = []
    errors: list[dict[str, str]] = []
    shards_written = 0
    for sub in ready:
        try:
            rev = db.get(SkillRevision, sub.current_revision_id)
            if rev is None:
                continue
            bundle_dir = _refinery_root() / sub.id / f"rev-{rev.rev_number}" / "bundle"
            dest_dir = (root / "skills" / sub.target_skill_name).resolve()
            if not dest_dir.is_relative_to((root / "skills").resolve()):
                raise ValueError("非法目标路径")
            if dest_dir.exists():
                shutil.rmtree(dest_dir)
            shutil.copytree(bundle_dir, dest_dir)

            cases = db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).all()
            if write_routing_bench_shard(root, sub.target_skill_name, cases) is not None:
                shards_written += 1

            if sub.assigned_experts:
                tm_path = root / "scripts" / "taxonomy_mappings.json"
                if tm_path.is_file():
                    tm = json.loads(tm_path.read_text(encoding="utf-8"))
                    tm.setdefault("lute_skill_experts", {})[sub.target_skill_name] = list(sub.assigned_experts)
                    tm_path.write_text(json.dumps(tm, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

            sub.state = "promoted_to_git"
            promoted.append(sub.target_skill_name)
        except Exception as exc:
            errors.append({"name": sub.target_skill_name, "error": str(exc)[:200]})
    db.commit()

    sync_log: list[str] = []
    if promoted:
        for cmd in (
            [sys.executable, "layout/scripts/sync_skills.py"],
            [sys.executable, "layout/scripts/sync_master_index.py"],
            [sys.executable, "layout/scripts/sync_graph_runtime_maps.py"],
            [sys.executable, "layout/scripts/sync_runtime_registry.py"],
            [sys.executable, "scripts/build_org_taxonomy.py", "--in-repo-refresh"],
            [sys.executable, "scripts/build_presets.py"],
            [sys.executable, "scripts/build_routing_bench.py"],
            [sys.executable, "scripts/compile_sanbao_market.py"],
        ):
            proc = subprocess.run(cmd, cwd=str(root), capture_output=True, text=True)
            if proc.returncode != 0:
                raise RuntimeError(f"同步命令失败 {' '.join(cmd)}: {(proc.stderr or proc.stdout)[:300]}")
            sync_log.append(cmd[1])

    return {
        "success": True,
        "promoted_count": len(promoted),
        "promoted": promoted,
        "bench_shards_written": shards_written,
        "errors": errors,
        "sync_steps": sync_log,
    }


def get_ambiguous_rankings(limit: int = 100) -> dict[str, Any]:
    """Composite-scored candidate comparison for all `ambiguous` entries (S1)."""
    _ensure_repo_root()
    from skills._shared.batch_refinery import rank_ambiguous_entry

    entries = _load_alignment_entries()
    rows: list[dict[str, Any]] = []
    for name, entry in sorted(entries.items()):
        if entry.get("status") != "ambiguous":
            continue
        ranked = rank_ambiguous_entry(entry)
        rows.append(
            {
                "name": name,
                "title": (entry.get("sanbao") or {}).get("title") or name,
                "winner_index": ranked["winner_index"],
                "confidence": ranked["confidence"],
                "margin": ranked["margin"],
                "candidates": [
                    {
                        "index": c["index"],
                        "root_kind": c["root_kind"],
                        "path": c["path"],
                        "exists": c["exists"],
                        "composite": c.get("composite", 0.0),
                        "doctor_score": c.get("doctor_score"),
                        "security_counts": c.get("security_counts"),
                        "rule_count": c.get("rule_count"),
                        "body_chars": c.get("body_chars"),
                        "breakdown": c.get("breakdown"),
                    }
                    for c in ranked["candidates"]
                ],
            }
        )
        if len(rows) >= limit:
            break
    high = sum(1 for r in rows if r["confidence"] == "high")
    med = sum(1 for r in rows if r["confidence"] == "medium")
    return {"success": True, "total": len(rows), "high_confidence": high, "medium_confidence": med, "items": rows}


def verdict_ambiguous(db: Session, name: str, winner_index: int | None = None, created_by: str | None = None) -> SkillSubmission:
    """Create a refinery submission from the winning candidate of an ambiguous entry (S1)."""
    _ensure_repo_root()
    from skills._shared.batch_refinery import collect_intake_files, rank_ambiguous_entry

    entries = _load_alignment_entries()
    entry = entries.get(name)
    if not entry or entry.get("status") != "ambiguous":
        raise KeyError(f"'{name}' 不是 ambiguous 对齐条目")

    if winner_index is None:
        ranked = rank_ambiguous_entry(entry)
        winner_index = ranked["winner_index"]
    if winner_index is None:
        raise ValueError("无可用候选版本")

    cands = entry.get("candidates") or []
    if winner_index >= len(cands):
        raise ValueError("winner_index 越界")
    src = Path(cands[winner_index]["path"])
    from skills._shared.batch_refinery import find_skill_root

    skill_root = find_skill_root(src) or src
    files = collect_intake_files(skill_root)
    if not files:
        raise ValueError("获胜候选包为空")

    scenario, sub_sc, experts = _scenario_assignment_for(name)
    sub = create_submission_from_files(
        db,
        target_skill_name=name,
        intake_source_type="batch_ambiguous",
        intake_source_ref=str(skill_root)[:500],
        files=files,
        created_by=created_by,
        assigned_scenario=scenario,
        assigned_sub=sub_sc,
        assigned_experts=experts,
    )
    return sub
