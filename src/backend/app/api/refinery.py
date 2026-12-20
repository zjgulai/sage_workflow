"""Skill Refinery Workbench API (T1–T7, ADR-0004)."""

from __future__ import annotations

import json
import urllib.request
from pathlib import Path
from typing import Any, Literal, Optional

from fastapi import APIRouter, Depends, File, Form, HTTPException, Query, Request, Response, UploadFile
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session

from app.core.config import get_settings
from app.core.database import get_db
from app.models.refinery import (
    SkillMarketTelemetry,
    SkillRetroEvent,
    SkillRevision,
    SkillRoutingCase,
    SkillRuleLedger,
    SkillSubmission,
)
from app.services.refinery_service import (
    _ensure_repo_root,
    _refinery_root,
    analyze_deprecation_impact,
    auto_advance_submission,
    batch_import_wave,
    batch_preview,
    batch_promote_ready,
    compute_twin_candidates,
    create_new_revision,
    create_submission_from_files,
    export_promotion_bundle_zip,
    get_ambiguous_rankings,
    get_six_gate_summary,
    import_from_sanbao_alignment,
    list_diff_lines,
    promote_submission,
    run_graded_evaluation,
    run_what_if_routing_sandbox,
    run_zero_cost_gates,
    verdict_ambiguous,
)

router = APIRouter(prefix="/api/refinery", tags=["Refinery"])


class PasteIntakeRequest(BaseModel):
    target_skill_name: str = Field(..., min_length=2, max_length=63)
    skill_md_content: str = Field(..., min_length=10, max_length=300_000)
    source_url: str = ""
    assigned_scenario: Optional[str] = None
    assigned_experts: list[str] = Field(default_factory=list)


class SanbaoQueueIntakeRequest(BaseModel):
    sanbao_name: str = Field(..., min_length=2, max_length=120)


class TriageUpdateRequest(BaseModel):
    triage_decision: Literal["create_new", "merge_existing", "doc_only", "reject"]
    merge_target_skill: Optional[str] = None
    triage_note: str = ""
    target_skill_name: Optional[str] = None


class RevisionCreateRequest(BaseModel):
    skill_md_content: Optional[str] = None
    extra_files: Optional[dict[str, str]] = None
    apply_deterministic_normalize: bool = False
    change_note: str = ""


class RuleDispositionRequest(BaseModel):
    disposition: Literal["UNRESOLVED", "MIGRATED", "REWRITTEN", "DROPPED"]
    destination_anchor: str = ""
    reason: str = ""
    evidence: str = ""


class RoutingCaseCreateRequest(BaseModel):
    kind: Literal["positive", "hard_negative"]
    query: str = Field(..., min_length=2, max_length=400)
    avoid_skill: Optional[str] = None


class GradedEvalRequest(BaseModel):
    grade: Literal["L1", "L2", "L3"]
    reviewer_note: str = ""
    max_budget_usd: float = 0.50
    checklist_passed: bool = True
    xpert_execute: bool = False
    xpert_tid: Optional[str] = None
    max_token_units: int = 200_000


class AssignmentUpdateRequest(BaseModel):
    assigned_scenario: Optional[str] = None
    assigned_sub: Optional[str] = None
    assigned_experts: list[str] = Field(default_factory=list)


class PromoteRequest(BaseModel):
    mode: Literal["auto", "local_git", "canary_overlay"] = "auto"
    canary_ttl_hours: int = 72


class RetroCreateRequest(BaseModel):
    skill_name: str = Field(..., min_length=2, max_length=120)
    phenomenon: str = Field(..., min_length=4)
    root_cause: str = ""
    countermeasure: str = ""


def _serialize_sub(db: Session, sub: SkillSubmission) -> dict[str, Any]:
    gates = get_six_gate_summary(db, sub)
    return {
        "id": sub.id,
        "slug": sub.slug,
        "target_skill_name": sub.target_skill_name,
        "display_name": sub.display_name,
        "intake_source_type": sub.intake_source_type,
        "intake_source_ref": sub.intake_source_ref,
        "triage_decision": sub.triage_decision,
        "merge_target_skill": sub.merge_target_skill,
        "triage_note": sub.triage_note,
        "eval_grade": sub.eval_grade,
        "assigned_scenario": sub.assigned_scenario,
        "assigned_sub": sub.assigned_sub,
        "assigned_experts": sub.assigned_experts or [],
        "state": sub.state,
        "current_revision_id": sub.current_revision_id,
        "gates_summary": gates,
        "created_at": sub.created_at.isoformat() if sub.created_at else "",
        "updated_at": sub.updated_at.isoformat() if sub.updated_at else "",
    }


@router.get("/submissions")
def list_submissions(state: str | None = Query(default=None), db: Session = Depends(get_db)) -> dict[str, Any]:
    q = db.query(SkillSubmission)
    if state:
        q = q.filter(SkillSubmission.state == state)
    subs = q.order_by(SkillSubmission.updated_at.desc()).all()
    items = [_serialize_sub(db, s) for s in subs]
    counts: dict[str, int] = {}
    for s in db.query(SkillSubmission).all():
        counts[s.state] = counts.get(s.state, 0) + 1
    return {"success": True, "items": items, "counts": counts}


@router.get("/sanbao-queue")
def list_sanbao_pending_queue(
    status: str | None = Query(default=None),
    q: str = Query(default=""),
    limit: int = Query(default=60, ge=1, le=300),
) -> dict[str, Any]:
    """Browse Sanbao 377 alignment queue (`governed`/`resolved`/`ambiguous`/`missing`) for one-click refinery intake."""
    root = _ensure_repo_root()
    align_path = root / "assets" / "sanbao-alignment.json"
    if not align_path.is_file():
        return {"success": True, "counts": {}, "items": []}
    data = json.loads(align_path.read_text(encoding="utf-8"))
    entries = data.get("entries", {})
    ql = q.strip().lower()
    items = []
    for name, entry in entries.items():
        st = entry.get("status", "")
        if st == "already-in-lute":
            continue
        if status and st != status:
            continue
        meta = entry.get("sanbao") or {}
        if ql and ql not in name.lower() and ql not in str(meta.get("title", "")).lower():
            continue
        items.append(
            {
                "name": name,
                "title": meta.get("title") or name,
                "category": meta.get("categoryTitle") or meta.get("category") or "",
                "status": st,
                "has_canonical": bool((entry.get("canonical") or {}).get("path")),
                "candidate_count": len(entry.get("candidates") or []),
            }
        )
    return {"success": True, "counts": data.get("meta", {}).get("counts", {}), "total": len(items), "items": items[:limit]}


@router.post("/submissions/paste")
def intake_paste_or_url(body: PasteIntakeRequest, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    md_text = body.skill_md_content
    src_type = "paste_md"
    if body.source_url.strip():
        parsed = urlparse(body.source_url.strip())
        if parsed.scheme != "https":
            raise HTTPException(400, "仅允许 https:// 外部链接")
        src_type = "github_url"
        if len(md_text.strip()) < 20:
            try:
                req = urllib.request.Request(body.source_url.strip(), headers={"User-Agent": "Sage-Refinery/1.0"})
                with urllib.request.urlopen(req, timeout=10) as r:
                    md_text = r.read(300_000).decode("utf-8", errors="replace")
            except Exception as exc:
                raise HTTPException(400, f"拉取远端 SKILL.md 失败: {exc}") from exc

    try:
        sub = create_submission_from_files(
            db,
            target_skill_name=body.target_skill_name,
            intake_source_type=src_type,
            intake_source_ref=body.source_url.strip() or "manual-paste",
            files={"SKILL.md": md_text.encode("utf-8")},
            created_by=getattr(request.state, "user_id", None),
            assigned_scenario=body.assigned_scenario,
            assigned_experts=body.assigned_experts,
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "data": _serialize_sub(db, sub)}


@router.post("/submissions/upload")
async def intake_upload_zip(
    request: Request,
    target_skill_name: str = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
) -> dict[str, Any]:
    raw = await file.read()
    fname = (file.filename or "").lower()
    try:
        if fname.endswith(".zip"):
            sub = create_submission_from_files(
                db,
                target_skill_name=target_skill_name,
                intake_source_type="upload_zip",
                intake_source_ref=file.filename or "upload.zip",
                zip_bytes=raw,
                created_by=getattr(request.state, "user_id", None),
            )
        elif fname.endswith(".md"):
            sub = create_submission_from_files(
                db,
                target_skill_name=target_skill_name,
                intake_source_type="upload_zip",
                intake_source_ref=file.filename or "SKILL.md",
                files={"SKILL.md": raw},
                created_by=getattr(request.state, "user_id", None),
            )
        else:
            raise ValueError("仅支持上传 .zip 技能包或 .md 文件")
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "data": _serialize_sub(db, sub)}


@router.post("/submissions/from-sanbao")
def intake_from_sanbao(body: SanbaoQueueIntakeRequest, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    try:
        sub = import_from_sanbao_alignment(db, body.sanbao_name, created_by=getattr(request.state, "user_id", None))
    except KeyError as exc:
        raise HTTPException(404, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "data": _serialize_sub(db, sub)}


@router.get("/submissions/{submission_id}")
def get_submission_detail(submission_id: str, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")

    revs = (
        db.query(SkillRevision)
        .filter(SkillRevision.submission_id == sub.id)
        .order_by(SkillRevision.rev_number.desc())
        .all()
    )
    cur_rev = revs[0] if revs else None
    skill_md = ""
    compiled_md = ""
    bundle_files: list[str] = []
    if cur_rev:
        bdir = _refinery_root() / sub.id / f"rev-{cur_rev.rev_number}" / "bundle"
        if (bdir / "SKILL.md").is_file():
            skill_md = (bdir / "SKILL.md").read_text(encoding="utf-8", errors="replace")
            from skills._shared.market_compiler import collect_sanbao_bundle_files, compile_self_contained_skill_md

            compiled_md = compile_self_contained_skill_md(bdir)
            bundle_files = [rel for rel, _ in collect_sanbao_bundle_files(bdir)]

    rules = db.query(SkillRuleLedger).filter(SkillRuleLedger.submission_id == sub.id).all()
    cases = db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).all()
    diff = list_diff_lines(sub.id, cur_rev.rev_number) if cur_rev else []
    twins = compute_twin_candidates(skill_md, sub.target_skill_name) if skill_md else []

    return {
        "success": True,
        "data": {
            **_serialize_sub(db, sub),
            "revisions": [
                {
                    "id": r.id,
                    "rev_number": r.rev_number,
                    "bundle_sha256": r.bundle_sha256,
                    "compiled_md_chars": r.compiled_md_chars,
                    "bundle_file_count": r.bundle_file_count,
                    "change_note": r.change_note,
                    "created_at": r.created_at.isoformat(),
                }
                for r in revs
            ],
            "skill_md": skill_md,
            "compiled_skill_md": compiled_md,
            "bundle_files": bundle_files,
            "diff": diff,
            "twins": twins,
            "rules": [
                {
                    "id": r.id,
                    "rule_code": r.rule_code,
                    "source_anchor": r.source_anchor,
                    "rule_text": r.rule_text,
                    "disposition": r.disposition,
                    "destination_anchor": r.destination_anchor,
                    "reason": r.reason,
                    "evidence": r.evidence,
                }
                for r in rules
            ],
            "routing_cases": [
                {"id": c.id, "kind": c.kind, "query": c.query, "avoid_skill": c.avoid_skill}
                for c in cases
            ],
        },
    }


@router.patch("/submissions/{submission_id}/triage")
def update_triage(submission_id: str, body: TriageUpdateRequest, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    sub.triage_decision = body.triage_decision
    sub.merge_target_skill = body.merge_target_skill
    sub.triage_note = body.triage_note
    if body.target_skill_name:
        sub.target_skill_name = body.target_skill_name.strip().lower()
    if body.triage_decision in ("doc_only", "reject"):
        sub.state = "closed_rejected"
    else:
        sub.state = "triaged"
    db.commit()
    rev = db.get(SkillRevision, sub.current_revision_id) if sub.current_revision_id else None
    if rev:
        run_zero_cost_gates(db, sub, rev)
    return {"success": True, "data": _serialize_sub(db, sub)}


@router.post("/submissions/{submission_id}/revisions")
def create_revision_endpoint(
    submission_id: str, body: RevisionCreateRequest, db: Session = Depends(get_db)
) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    try:
        rev = create_new_revision(
            db,
            sub,
            skill_md_content=body.skill_md_content,
            extra_files=body.extra_files,
            apply_deterministic_normalize=body.apply_deterministic_normalize,
            change_note=body.change_note,
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "revision_id": rev.id, "rev_number": rev.rev_number}


@router.patch("/submissions/{submission_id}/rules/{rule_id}")
def update_rule_disposition(
    submission_id: str, rule_id: str, body: RuleDispositionRequest, db: Session = Depends(get_db)
) -> dict[str, Any]:
    rule = db.query(SkillRuleLedger).filter(SkillRuleLedger.id == rule_id, SkillRuleLedger.submission_id == submission_id).first()
    if not rule:
        raise HTTPException(404, "Rule not found")
    if body.disposition == "DROPPED" and not body.reason.strip():
        raise HTTPException(400, "标记为 DROPPED 必须填写明确理由")
    rule.disposition = body.disposition
    rule.destination_anchor = body.destination_anchor
    rule.reason = body.reason
    rule.evidence = body.evidence
    db.commit()
    sub = db.get(SkillSubmission, submission_id)
    rev = db.get(SkillRevision, sub.current_revision_id) if sub and sub.current_revision_id else None
    if sub and rev:
        run_zero_cost_gates(db, sub, rev)
    return {"success": True}


@router.post("/submissions/{submission_id}/routing-cases")
def add_routing_case(
    submission_id: str, body: RoutingCaseCreateRequest, db: Session = Depends(get_db)
) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    case = SkillRoutingCase(
        submission_id=sub.id,
        kind=body.kind,
        query=body.query.strip(),
        avoid_skill=body.avoid_skill,
        expected_skill=sub.target_skill_name if body.kind == "positive" else None,
    )
    db.add(case)
    db.commit()
    return {"success": True, "id": case.id}


@router.delete("/submissions/{submission_id}/routing-cases/{case_id}")
def delete_routing_case(submission_id: str, case_id: str, db: Session = Depends(get_db)) -> dict[str, Any]:
    case = db.query(SkillRoutingCase).filter(SkillRoutingCase.id == case_id, SkillRoutingCase.submission_id == submission_id).first()
    if not case:
        raise HTTPException(404, "Routing case not found")
    db.delete(case)
    db.commit()
    return {"success": True}


@router.post("/submissions/{submission_id}/simulate-routing")
def simulate_routing_endpoint(submission_id: str, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub or not sub.current_revision_id:
        raise HTTPException(404, "Submission or revision not found")
    rev = db.get(SkillRevision, sub.current_revision_id)
    assert rev is not None
    run = run_what_if_routing_sandbox(db, sub, rev)
    return {"success": True, "status": run.status, "score": run.score, "metrics": run.metrics_json, "findings": run.findings_json}


@router.post("/submissions/{submission_id}/evaluate")
def evaluate_submission_endpoint(submission_id: str, body: GradedEvalRequest, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub or not sub.current_revision_id:
        raise HTTPException(404, "Submission or revision not found")
    rev = db.get(SkillRevision, sub.current_revision_id)
    assert rev is not None
    try:
        run = run_graded_evaluation(
            db,
            sub,
            rev,
            grade=body.grade,
            reviewer_note=body.reviewer_note,
            max_budget_usd=body.max_budget_usd,
            checklist_passed=body.checklist_passed,
            xpert_execute=body.xpert_execute,
            xpert_tid=body.xpert_tid,
            max_token_units=body.max_token_units,
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "status": run.status, "score": run.score, "metrics": run.metrics_json, "findings": run.findings_json}


@router.patch("/submissions/{submission_id}/assignment")
def update_assignment(submission_id: str, body: AssignmentUpdateRequest, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    sub.assigned_scenario = body.assigned_scenario
    sub.assigned_sub = body.assigned_sub
    sub.assigned_experts = body.assigned_experts
    db.commit()
    return {"success": True, "data": _serialize_sub(db, sub)}


@router.post("/submissions/{submission_id}/promote")
def promote_endpoint(submission_id: str, body: PromoteRequest, db: Session = Depends(get_db)) -> dict[str, Any]:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    try:
        res = promote_submission(db, sub, mode=body.mode, canary_ttl_hours=body.canary_ttl_hours)
    except PermissionError as exc:
        raise HTTPException(409, str(exc)) from exc
    except (OSError, ValueError, RuntimeError) as exc:
        raise HTTPException(400, str(exc)) from exc
    return {"success": True, "data": res}


@router.get("/submissions/{submission_id}/promotion-bundle.zip")
def download_promotion_bundle(submission_id: str, db: Session = Depends(get_db)) -> Response:
    sub = db.get(SkillSubmission, submission_id)
    if not sub:
        raise HTTPException(404, "Submission not found")
    zbytes = export_promotion_bundle_zip(db, sub)
    return Response(
        content=zbytes,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="promote-{sub.target_skill_name}.zip"'},
    )


@router.get("/telemetry")
def get_telemetry_and_retro(db: Session = Depends(get_db)) -> dict[str, Any]:
    rows = db.query(SkillMarketTelemetry).order_by(SkillMarketTelemetry.day.desc()).limit(200).all()
    retros = db.query(SkillRetroEvent).order_by(SkillRetroEvent.updated_at.desc()).limit(100).all()
    return {
        "success": True,
        "telemetry": [
            {
                "day": r.day,
                "skill_id": r.skill_id,
                "version": r.version,
                "preview_count": r.preview_count,
                "bundle_download_count": r.bundle_download_count,
            }
            for r in rows
        ],
        "retros": [
            {
                "id": ev.id,
                "skill_name": ev.skill_name,
                "phenomenon": ev.phenomenon,
                "root_cause": ev.root_cause,
                "countermeasure": ev.countermeasure,
                "recurrence_count": ev.recurrence_count,
                "status": ev.status,
                "linked_submission_id": ev.linked_submission_id,
                "updated_at": ev.updated_at.isoformat() if ev.updated_at else "",
            }
            for ev in retros
        ],
    }


@router.post("/retro")
def create_retro_event(body: RetroCreateRequest, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    existing = (
        db.query(SkillRetroEvent)
        .filter(SkillRetroEvent.skill_name == body.skill_name, SkillRetroEvent.phenomenon == body.phenomenon)
        .first()
    )
    if existing:
        existing.recurrence_count += 1
        if body.root_cause:
            existing.root_cause = body.root_cause
        if body.countermeasure:
            existing.countermeasure = body.countermeasure
        db.commit()
        return {"success": True, "id": existing.id, "recurrence_count": existing.recurrence_count}

    ev = SkillRetroEvent(
        skill_name=body.skill_name,
        phenomenon=body.phenomenon,
        root_cause=body.root_cause,
        countermeasure=body.countermeasure,
        created_by=getattr(request.state, "user_id", None),
    )
    db.add(ev)
    db.commit()
    return {"success": True, "id": ev.id, "recurrence_count": 1}


@router.post("/retro/{retro_id}/spawn-refinery")
def spawn_refinery_from_retro(retro_id: str, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    ev = db.get(SkillRetroEvent, retro_id)
    if not ev:
        raise HTTPException(404, "Retro event not found")
    root = _ensure_repo_root()
    skill_dir = root / "skills" / ev.skill_name
    if not (skill_dir / "SKILL.md").is_file():
        raise HTTPException(404, f"正式目录未找到技能 {ev.skill_name}")
    files = {
        f.relative_to(skill_dir).as_posix(): f.read_bytes()
        for f in sorted(skill_dir.rglob("*"))
        if f.is_file() and "__pycache__" not in f.parts
    }
    sub = create_submission_from_files(
        db,
        target_skill_name=ev.skill_name,
        intake_source_type="local_inventory",
        intake_source_ref=f"retro:{ev.id}",
        files=files,
        created_by=getattr(request.state, "user_id", None),
    )
    sub.triage_decision = "merge_existing"
    sub.merge_target_skill = ev.skill_name
    sub.triage_note = f"由实战坑点回流自动拉起: {ev.phenomenon[:120]}"
    ev.status = "refining"
    ev.linked_submission_id = sub.id
    db.commit()
    return {"success": True, "submission_id": sub.id}


@router.get("/deprecate/{skill_name}/impact")
def check_deprecation_impact(skill_name: str) -> dict[str, Any]:
    return {"success": True, "data": analyze_deprecation_impact(skill_name)}


# ---------------------------------------------------------------------------
# S1: Batch refinery & ambiguity resolution endpoints (ADR-0005)
# ---------------------------------------------------------------------------


class BatchRunRequest(BaseModel):
    source: Literal["all", "governed", "resolved", "tier-a"] = "all"
    limit: int = Field(default=20, ge=1, le=300)
    download_accio: bool = True
    auto_advance: bool = True


class BatchPromoteRequest(BaseModel):
    limit: int = Field(default=200, ge=1, le=400)


class AmbiguousVerdictRequest(BaseModel):
    winner_index: Optional[int] = None
    auto_advance: bool = True


@router.get("/batch/preview")
def get_batch_preview(source: str = Query(default="all")) -> dict[str, Any]:
    """Dry-run resolution of batch sources (governed/resolved/tier-a) without DB writes."""
    return batch_preview(source=source)


@router.post("/batch/run")
def run_batch_import(body: BatchRunRequest, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    """Execute one resumable batch ingestion wave (idempotent per target slug)."""
    return batch_import_wave(
        db,
        source=body.source,
        limit=body.limit,
        download_accio=body.download_accio,
        auto_advance=body.auto_advance,
        created_by=getattr(request.state, "user_id", None),
    )


@router.get("/batch/status")
def get_batch_status(db: Session = Depends(get_db)) -> dict[str, Any]:
    """Batch wave checkpoint history plus current pipeline funnel counts."""
    cp = _refinery_root() / "batch-checkpoint.json"
    history = json.loads(cp.read_text(encoding="utf-8")) if cp.is_file() else {"waves": []}
    funnel: dict[str, int] = {}
    ready = 0
    for s in db.query(SkillSubmission).all():
        funnel[s.state] = funnel.get(s.state, 0) + 1
        if s.state in ("verifying", "refining", "triaged") and get_six_gate_summary(db, s)["all_passed"]:
            ready += 1
    return {"success": True, "waves": history.get("waves", [])[-12:], "funnel": funnel, "promotion_ready": ready}


@router.post("/batch/promote")
def run_batch_promote(body: BatchPromoteRequest, db: Session = Depends(get_db)) -> dict[str, Any]:
    """Mass-promote all six-gate-green submissions with a single final sync pipeline."""
    try:
        return batch_promote_ready(db, limit=body.limit)
    except (OSError, RuntimeError) as exc:
        raise HTTPException(409, str(exc)) from exc


@router.get("/ambiguous")
def list_ambiguous_rankings(limit: int = Query(default=100, ge=1, le=120)) -> dict[str, Any]:
    """Composite-scored multi-version comparison for the 82 ambiguous entries."""
    return get_ambiguous_rankings(limit=limit)


@router.post("/ambiguous/{name}/verdict")
def verdict_ambiguous_endpoint(name: str, body: AmbiguousVerdictRequest, request: Request, db: Session = Depends(get_db)) -> dict[str, Any]:
    """Pick the winning candidate (or accept the auto-ranked winner) and ingest it."""
    try:
        sub = verdict_ambiguous(db, name, winner_index=body.winner_index, created_by=getattr(request.state, "user_id", None))
    except (KeyError, ValueError) as exc:
        raise HTTPException(400, str(exc)) from exc
    result: dict[str, Any] = {"success": True, "submission_id": sub.id, "triage": sub.triage_decision}
    if body.auto_advance and sub.triage_decision == "create_new":
        adv = auto_advance_submission(db, sub)
        result["gates_all_passed"] = adv.get("gates_all_passed")
        result["missing"] = adv.get("missing")
    return result

