from __future__ import annotations

from urllib.parse import quote

from fastapi import APIRouter, Depends, HTTPException, Query, Request
from fastapi.responses import Response
from sqlalchemy.orm import Session

from app.core.database import get_db
from app.core.config import get_settings
from app.models.workspace import Report, WorkflowRun
from app.schemas.workspace import ReportResponse
from app.services.routing import RoutingService

router = APIRouter(prefix="/api/reports", tags=["Reports"])


def _check_report_owner(report_or_run, request: Request) -> None:
    ws = getattr(report_or_run, "workspace", None)
    if ws is None and hasattr(report_or_run, "workflow_run") and report_or_run.workflow_run is not None:
        ws = report_or_run.workflow_run.workspace
    req_uid = getattr(request.state, "user_id", None)
    if ws is not None and ws.user_id is not None and req_uid is not None and ws.user_id != req_uid:
        raise HTTPException(403, "Forbidden: report belongs to another user")


@router.get("/{report_id}", response_model=dict)
def get_report(report_id: str, request: Request, db: Session = Depends(get_db)):
    """Get a report by ID."""
    report = db.get(Report, report_id)
    if not report:
        raise HTTPException(404, "Report not found")
    _check_report_owner(report, request)
    return {
        "success": True,
        "data": ReportResponse.model_validate(report).model_dump(mode="json"),
    }


@router.post("/", response_model=dict)
def create_report(
    request: Request,
    run_id: str = Query(..., description="Workflow run ID to generate report for"),
    db: Session = Depends(get_db),
):
    """Generate a report skeleton for a workflow run."""
    run = db.get(WorkflowRun, run_id)
    if not run:
        raise HTTPException(404, "WorkflowRun not found")
    _check_report_owner(run, request)

    # Check if report already exists
    existing = db.query(Report).filter(Report.workflow_run_id == run_id).first()
    if existing:
        return {
            "success": True,
            "data": ReportResponse.model_validate(existing).model_dump(mode="json"),
        }

    # Generate skeleton from template
    rs = RoutingService(get_settings())
    wf = rs.get_workflow(run.template_id)
    title = wf["name"] if wf else run.goal

    report = Report(
        workflow_run_id=run_id,
        title=f"{title} · 分析报告",
        summary=f"基于 {run.template_id} 工作流的分析报告。涉及 {len(run.jobs)} 个 Skill。",
        verdict="hold",
        score=0.0,
        evidence={
            "template_id": run.template_id,
            "jobs": [j.skill_name for j in run.jobs],
        },
        actions=[
            {
                "action": f"执行 {j.skill_name}",
                "skill": j.skill_name,
                "status": "pending",
            }
            for j in run.jobs
        ],
        next_recommendations=[
            "查看各 Skill 输出",
            "确认行动项优先级",
        ],
    )
    db.add(report)
    db.commit()
    db.refresh(report)
    return {
        "success": True,
        "data": ReportResponse.model_validate(report).model_dump(mode="json"),
    }


@router.get("/{report_id}/pdf")
def download_report_pdf(report_id: str, request: Request, db: Session = Depends(get_db)):
    """Download report as PDF."""
    report = db.get(Report, report_id)
    if not report:
        raise HTTPException(404, "Report not found")
    _check_report_owner(report, request)

    from app.services.pdf_exporter import export_report_to_pdf

    pdf_bytes = export_report_to_pdf(report)

    filename = f"report_{report.title[:20]}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"
        },
    )
