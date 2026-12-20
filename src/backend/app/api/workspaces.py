from __future__ import annotations

import copy
import hashlib
import io
import csv
from pathlib import Path

from fastapi import APIRouter, Depends, Header, HTTPException, Query, Request
from sqlalchemy.orm import Session

from app.core.database import get_db
from app.core.config import get_settings
from app.models.workspace import (
    JOB_STATUSES,
    WORKFLOW_RUN_STATUSES,
    Workspace,
    WorkflowRun,
    Job,
    Report,
    RunExecutionIdempotency,
)
from app.schemas.workspace import (
    WorkspaceCreate,
    WorkspaceUpdate,
    WorkspaceResponse,
    WorkflowRunCreate,
    WorkflowRunResponse,
)
from app.services.routing import RoutingService
from app.services.skill_sandbox import audit_skill as _audit_skill
from app.services.state_mapping import (
    derive_overall_state,
    map_job_status,
    map_run_status,
    to_contract_run_ref,
)

router = APIRouter(prefix="/api/workspaces", tags=["Workspaces"])

# ── Workspace CRUD ────────────────────────────────────────────────────────────


def _assert_workspace_owner(ws: Workspace, request: Request) -> None:
    req_uid = getattr(request.state, "user_id", None)
    if ws.user_id is not None and req_uid is not None and ws.user_id != req_uid:
        raise HTTPException(403, "Forbidden: workspace belongs to another user")


@router.post("/", response_model=dict)
def create_workspace(body: WorkspaceCreate, request: Request, db: Session = Depends(get_db)):
    """Create a new workspace."""
    ws = Workspace(name=body.name, user_id=getattr(request.state, "user_id", None))
    db.add(ws)
    db.commit()
    db.refresh(ws)
    data = WorkspaceResponse(
        id=ws.id,
        name=ws.name,
        created_at=ws.created_at,
        updated_at=ws.updated_at,
        run_count=0,
    ).model_dump(mode="json")
    return {"success": True, "data": data}


@router.get("/", response_model=dict)
def list_workspaces(request: Request, db: Session = Depends(get_db)):
    """List workspaces scoped to the current user when authenticated."""
    req_uid = getattr(request.state, "user_id", None)
    q = db.query(Workspace)
    if req_uid is not None:
        q = q.filter((Workspace.user_id == req_uid) | (Workspace.user_id.is_(None)))
    workspaces = q.order_by(Workspace.updated_at.desc()).all()
    data = []
    for ws in workspaces:
        data.append(
            WorkspaceResponse(
                id=ws.id,
                name=ws.name,
                created_at=ws.created_at,
                updated_at=ws.updated_at,
                run_count=len(ws.runs),
            ).model_dump()
        )
    return {"success": True, "data": data}


@router.get("/{workspace_id}", response_model=dict)
def get_workspace(workspace_id: str, request: Request, db: Session = Depends(get_db)):
    """Get workspace with its runs."""
    ws = db.get(Workspace, workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    _assert_workspace_owner(ws, request)

    runs = [
        WorkflowRunResponse(
            id=r.id,
            workspace_id=r.workspace_id,
            template_id=r.template_id,
            goal=r.goal,
            status=r.status,
            created_at=r.created_at,
            updated_at=r.updated_at,
            job_count=len(r.jobs),
        ).model_dump()
        for r in ws.runs
    ]

    return {
        "success": True,
        "data": {
            "id": ws.id,
            "name": ws.name,
            "created_at": ws.created_at.isoformat(),
            "updated_at": ws.updated_at.isoformat(),
            "runs": runs,
            "uploads": [
                {
                    "id": u.id,
                    "filename": u.filename,
                    "content_type": u.content_type,
                    "file_size": u.file_size,
                    "created_at": u.created_at.isoformat(),
                }
                for u in ws.uploads
            ],
        },
    }


@router.patch("/{workspace_id}", response_model=dict)
def update_workspace(
    workspace_id: str, body: WorkspaceUpdate, request: Request, db: Session = Depends(get_db)
):
    """Update workspace name."""
    ws = db.get(Workspace, workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    _assert_workspace_owner(ws, request)
    if body.name is not None:
        ws.name = body.name
    db.commit()
    db.refresh(ws)
    data = WorkspaceResponse(
        id=ws.id,
        name=ws.name,
        created_at=ws.created_at,
        updated_at=ws.updated_at,
        run_count=len(ws.runs),
    ).model_dump(mode="json")
    return {"success": True, "data": data}


@router.delete("/{workspace_id}", response_model=dict)
def delete_workspace(workspace_id: str, request: Request, db: Session = Depends(get_db)):
    """Delete a workspace and all associated data."""
    ws = db.get(Workspace, workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    _assert_workspace_owner(ws, request)
    db.delete(ws)
    db.commit()
    return {"success": True, "data": {"deleted": workspace_id}}


# ── Workflow Run CRUD ────────────────────────────────────────────────────────


@router.post("/runs", response_model=dict)
def create_workflow_run(body: WorkflowRunCreate, request: Request, db: Session = Depends(get_db)):
    """Create a new workflow run with auto-generated jobs from template."""
    ws = db.get(Workspace, body.workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    _assert_workspace_owner(ws, request)

    run = WorkflowRun(
        workspace_id=body.workspace_id,
        template_id=body.template_id,
        goal=body.goal,
        status="draft",
    )
    db.add(run)
    db.flush()  # Get run.id before creating jobs

    # Load workflow template from routing service and create jobs
    rs = RoutingService(get_settings())
    wf = rs.get_workflow(body.template_id)
    if wf:
        for skill_name in wf.get("skills", []):
            job = Job(
                workflow_run_id=run.id,
                skill_name=skill_name,
                status="pending",
                input_payload={"goal": body.goal},
            )
            db.add(job)

    db.commit()
    db.refresh(run)
    data = WorkflowRunResponse(
        id=run.id,
        workspace_id=run.workspace_id,
        template_id=run.template_id,
        goal=run.goal,
        status=run.status,
        created_at=run.created_at,
        updated_at=run.updated_at,
        job_count=len(run.jobs),
    ).model_dump(mode="json")
    return {"success": True, "data": data}


@router.get("/runs/{run_id}", response_model=dict)
def get_workflow_run(run_id: str, request: Request, db: Session = Depends(get_db)):
    """Get workflow run details with jobs."""
    run = db.get(WorkflowRun, run_id)
    if not run:
        raise HTTPException(404, "WorkflowRun not found")
    if run.workspace:
        _assert_workspace_owner(run.workspace, request)

    jobs = []
    for j in run.jobs:
        try:
            job_contract_state = map_job_status(j.status)
        except ValueError:
            job_contract_state = "unknown"
        jobs.append({
            "id": j.id,
            "skill_name": j.skill_name,
            "status": j.status,
            "contract_state": job_contract_state,
            "input_payload": j.input_payload,
            "output_payload": j.output_payload,
            "error_message": j.error_message,
            "created_at": j.created_at.isoformat(),
        })

    return {
        "success": True,
        "data": {
            "id": run.id,
            "workspace_id": run.workspace_id,
            "template_id": run.template_id,
            "goal": run.goal,
            "status": run.status,
            "contract_state": map_run_status(run.status),
            "contract_run_ref": to_contract_run_ref(run.id),
            "created_at": run.created_at.isoformat(),
            "updated_at": run.updated_at.isoformat(),
            "jobs": jobs,
        },
    }


@router.patch("/runs/{run_id}/status", response_model=dict)
def update_run_status(
    run_id: str,
    request: Request,
    status: str = Query(..., description="New status: draft|running|completed|failed"),
    db: Session = Depends(get_db),
):
    """Update workflow run status."""
    valid_statuses = set(WORKFLOW_RUN_STATUSES)
    if status not in valid_statuses:
        raise HTTPException(400, f"Invalid status. Must be one of: {valid_statuses}")

    run = db.get(WorkflowRun, run_id)
    if not run:
        raise HTTPException(404, "WorkflowRun not found")
    if run.workspace:
        _assert_workspace_owner(run.workspace, request)

    run.status = status
    db.commit()
    db.refresh(run)
    data = WorkflowRunResponse(
        id=run.id,
        workspace_id=run.workspace_id,
        template_id=run.template_id,
        goal=run.goal,
        status=run.status,
        created_at=run.created_at,
        updated_at=run.updated_at,
        job_count=len(run.jobs),
    ).model_dump(mode="json")
    data["contract_run_ref"] = to_contract_run_ref(run.id)
    data["contract_state"] = map_run_status(run.status)
    return {"success": True, "data": data}


@router.post("/runs/{run_id}/cancel", response_model=dict)
def cancel_workflow_run(
    run_id: str,
    request: Request,
    db: Session = Depends(get_db),
):
    """Controlled cancel: only draft/running runs may be cancelled; terminal states are 409."""
    run = db.get(WorkflowRun, run_id)
    if not run:
        raise HTTPException(404, "WorkflowRun not found")
    if run.workspace:
        _assert_workspace_owner(run.workspace, request)
    if run.status not in {"draft", "running"}:
        raise HTTPException(409, f"WorkflowRun is already finalized: {run.status}")

    run.status = "cancelled"
    db.commit()
    db.refresh(run)
    data = WorkflowRunResponse(
        id=run.id,
        workspace_id=run.workspace_id,
        template_id=run.template_id,
        goal=run.goal,
        status=run.status,
        created_at=run.created_at,
        updated_at=run.updated_at,
        job_count=len(run.jobs),
    ).model_dump(mode="json")
    data["contract_run_ref"] = to_contract_run_ref(run.id)
    data["contract_state"] = map_run_status(run.status)
    return {"success": True, "data": data}


@router.post("/runs/{run_id}/execute", response_model=dict)
def execute_workflow(
    run_id: str,
    request: Request,
    real: bool = Query(False, description="Use real script execution (default: simulated)"),
    idempotency_key: str | None = Header(default=None, alias="Idempotency-Key"),
    db: Session = Depends(get_db),
):
    """Execute all jobs in a workflow run (simulated or real)."""
    run = db.get(WorkflowRun, run_id)
    if not run:
        raise HTTPException(404, "WorkflowRun not found")
    if run.workspace:
        _assert_workspace_owner(run.workspace, request)

    request_fingerprint = hashlib.sha256(f"{run_id}|real={bool(real)}".encode("utf-8")).hexdigest()
    if idempotency_key:
        record = (
            db.query(RunExecutionIdempotency)
            .filter(RunExecutionIdempotency.idempotency_key == idempotency_key)
            .first()
        )
        if record is not None:
            if record.run_id != run_id or record.request_fingerprint != request_fingerprint:
                raise HTTPException(409, "Idempotency-Key already used with a different request")
            return record.response_json

    # Set run to running
    run.status = "running"

    # Load template to know skill sequence
    rs = RoutingService(get_settings())
    wf = rs.get_workflow(run.template_id)

    if not wf:
        run.status = "failed"
        db.commit()
        raise HTTPException(400, f"Unknown template: {run.template_id}")

    skill_names = wf.get("skills", [])
    results = []
    execution_mode = "real" if real else "simulated"

    if real:
        # ── REAL EXECUTION ─────────────────────────────────────────
        from app.services.skill_runner import get_runner

        runner = get_runner()

        # Gather upload data as input context
        workspace = db.get(Workspace, run.workspace_id)
        upload_context, uploaded_files, primary_upload = _build_upload_context(workspace)
        execution_skill_names = _real_execution_skill_names(
            run.template_id,
            skill_names,
            has_primary_upload=primary_upload is not None,
        )

        combined_input = {
            "goal": run.goal,
            "template_id": run.template_id,
            "workflow_name": wf["name"],
            "uploads": upload_context,
            "uploaded_files": uploaded_files,
        }
        if primary_upload:
            combined_input.update({
                "input_path": primary_upload["path"],
                "file_path": primary_upload["path"],
                "primary_csv_path": primary_upload["path"],
                "filename": primary_upload["filename"],
            })

        # Execute each skill in sequence
        chain_results = runner.execute_chain(
            execution_skill_names,
            combined_input,
            timeout_seconds=60.0,
            **runner.runtime_policy_grants(execution_skill_names),
        )

        for idx, (skill_name, exec_result) in enumerate(zip(execution_skill_names, chain_results)):
            # Update job record
            job = (
                db.query(Job)
                .filter(Job.workflow_run_id == run_id, Job.skill_name == skill_name)
                .first()
            )
            if not job:
                job = Job(
                    workflow_run_id=run_id,
                    skill_name=skill_name,
                )
                db.add(job)
                db.flush()

            job.status = exec_result.status
            job.input_payload = combined_input
            job.output_payload = exec_result.output
            if exec_result.error:
                job.error_message = exec_result.error

            results.append({
                "skill": skill_name,
                "status": exec_result.status,
                "exit_code": exec_result.exit_code,
                "output_summary": _summarize_output(exec_result.output),
                "duration_ms": exec_result.duration_ms,
                "error": exec_result.error[:300] if exec_result.error else "",
            })

        deferred_skills = [name for name in skill_names if name not in execution_skill_names]
        for skill_name in deferred_skills:
            job = (
                db.query(Job)
                .filter(Job.workflow_run_id == run_id, Job.skill_name == skill_name)
                .first()
            )
            if not job:
                job = Job(workflow_run_id=run_id, skill_name=skill_name)
                db.add(job)
                db.flush()

            job.status = "skipped"
            job.input_payload = combined_input
            job.output_payload = {
                "summary": "Deferred: this local real-data loop only executes file-backed deterministic skills.",
                "reason": "not_local_csv_executable",
                "execution_mode": execution_mode,
            }
            results.append({
                "skill": skill_name,
                "status": "skipped",
                "exit_code": 0,
                "output_summary": job.output_payload["summary"],
                "duration_ms": 0.0,
                "error": "",
            })

        # Determine overall status (unknown 不得被推成 succeeded/failed)
        blocking_count = sum(1 for r in results if r["status"] in {"failed", "blocked"})
        unknown_count = sum(1 for r in results if r["status"] == "unknown")
        completed_count = sum(1 for r in results if r["status"] == "completed")
        if blocking_count > 0:
            run.status = "failed"
        elif unknown_count > 0:
            run.status = "unknown"
        elif completed_count == 0:
            run.status = "failed"
        else:
            run.status = "completed"

    else:
        # ── SIMULATED EXECUTION (existing logic) ───────────────────
        for idx, skill_name in enumerate(skill_names):
            job = (
                db.query(Job)
                .filter(Job.workflow_run_id == run_id, Job.skill_name == skill_name)
                .first()
            )
            if not job:
                job = Job(
                    workflow_run_id=run_id,
                    skill_name=skill_name,
                )
                db.add(job)
                db.flush()

            job.status = "completed"
            job.input_payload = {"goal": run.goal, "skill": skill_name}
            job.output_payload = {
                "status": "ok",
                "summary": f"Simulated execution of {skill_name}",
                "key_findings": [f"Finding {i+1} for {skill_name}" for i in range(3)],
            }
            results.append({
                "skill": skill_name,
                "status": "completed",
                "output_summary": f"Simulated output for {skill_name}",
            })

        run.status = "completed"

    # ── Generate report skeleton ───────────────────────────────────
    existing_report = (
        db.query(Report).filter(Report.workflow_run_id == run_id).first()
    )
    if not existing_report:
        # Build evidence and actions from real results
        evidence = {
            "template_id": run.template_id,
            "workflow_name": wf["name"],
            "jobs": skill_names,
            "executed_jobs": [r["skill"] for r in results if r["status"] == "completed"],
            "deferred_jobs": [r["skill"] for r in results if r["status"] == "skipped"],
            "execution_mode": execution_mode,
        }
        actions = []
        for r in results:
            status_label = "✅" if r["status"] == "completed" else "❌" if r["status"] == "failed" else "⏸️"
            actions.append({
                "action": f"{status_label} {r['skill']}: {r.get('output_summary', '')[:80]}",
                "skill": r["skill"],
                "status": r["status"],
            })

        # Determine verdict based on results
        completed_count = sum(1 for r in results if r["status"] == "completed")
        failed_count = sum(1 for r in results if r["status"] in {"failed", "blocked"})
        if failed_count == 0 and completed_count > 0:
            verdict = "go"
            score = 85.0
        elif failed_count > 0:
            verdict = "no_go"
            score = 25.0
        else:
            verdict = "hold"
            score = 50.0

        report = Report(
            workflow_run_id=run_id,
            title=f"{wf['name']} · 分析报告",
            summary=f"基于 {run.template_id} 工作流的{execution_mode}执行分析报告。涉及 {len(skill_names)} 个 Skill，{completed_count} 成功，{failed_count} 失败。",
            verdict=verdict,
            score=score,
            evidence=evidence,
            actions=actions,
            next_recommendations=[
                "查看各 Skill 输出详情",
                "确认行动项优先级",
            ] + ([f"排查失败 Skill: {[r['skill'] for r in results if r['status']=='failed']}"] if failed_count > 0 else []),
        )
        db.add(report)

    for r in results:
        try:
            r["contract_state"] = map_job_status(r["status"])
        except ValueError:
            r["contract_state"] = "unknown"
    all_jobs = db.query(Job).filter(Job.workflow_run_id == run_id).all()
    overall_contract_state = derive_overall_state(
        map_job_status(j.status) for j in all_jobs if j.status in JOB_STATUSES
    )

    db.commit()
    db.refresh(run)

    response_payload = {
        "success": True,
        "data": {
            "run_id": run.id,
            "contract_run_ref": to_contract_run_ref(run.id),
            "contract_state": overall_contract_state,
            "status": run.status,
            "execution_mode": execution_mode,
            "results": results,
        },
    }
    if idempotency_key:
        db.add(
            RunExecutionIdempotency(
                idempotency_key=idempotency_key,
                run_id=run_id,
                request_fingerprint=request_fingerprint,
                response_json=copy.deepcopy(response_payload),
            )
        )
        db.commit()
    return response_payload


@router.get("/security/audit/{skill_name}")
def audit_skill_security(skill_name: str):
    """Run security audit on a Skill's scripts."""
    from pathlib import Path

    skills_root = get_settings().repository_root / "skills"
    scripts_dir = skills_root / skill_name / "scripts"

    if not scripts_dir.exists():
        raise HTTPException(404, f"Skill not found: {skill_name}")

    result = _audit_skill(skill_name, scripts_dir)
    return {"success": True, "data": result.to_dict()}


def _summarize_output(output: dict) -> str:
    """从 Skill 输出中提取简短摘要。"""
    if not output:
        return ""
    for key in ("summary", "message", "result", "raw_output"):
        val = output.get(key)
        if val and isinstance(val, str):
            return val[:100]
    # Take first string value
    for val in output.values():
        if isinstance(val, str) and val.strip():
            return val.strip()[:100]
    return str(list(output.keys())) if output else ""


def _build_upload_context(workspace: Workspace | None) -> tuple[dict, list[dict], dict | None]:
    """Build JSON-safe upload context plus a primary file path for Skill execution."""
    upload_context: dict = {}
    uploaded_files: list[dict] = []
    primary_upload: dict | None = None

    if not workspace or not workspace.uploads:
        return upload_context, uploaded_files, primary_upload

    for u in workspace.uploads:
        upload_path = Path(u.storage_path)
        if not upload_path.exists():
            continue

        sample_rows = []
        try:
            content = upload_path.read_text(encoding="utf-8", errors="replace")
            reader = csv.DictReader(io.StringIO(content))
            sample_rows = [dict(row) for row in list(reader)[:5]]
        except Exception:
            sample_rows = []

        entry = {
            "id": u.id,
            "filename": u.filename,
            "path": str(upload_path),
            "row_count": u.row_count,
            "columns": (u.parsed_schema or {}).get("columns", []),
            "sample": sample_rows,
        }
        upload_context[u.filename] = entry
        uploaded_files.append(entry)
        if primary_upload is None and upload_path.suffix.lower() == ".csv":
            primary_upload = entry

    if primary_upload is None and uploaded_files:
        primary_upload = uploaded_files[0]
    return upload_context, uploaded_files, primary_upload


def _real_execution_skill_names(
    template_id: str,
    template_skills: list[str],
    has_primary_upload: bool,
) -> list[str]:
    """Select deterministic local skills for a real-data workflow run."""
    if template_id == "operations-optimization" and has_primary_upload:
        return ["ecom-csv-processor", "da-ecom-insights"]
    return template_skills
