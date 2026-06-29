from __future__ import annotations

from functools import lru_cache

from fastapi import APIRouter, Depends, HTTPException

from app.core.config import Settings, get_settings
from app.schemas.models import WorkflowDetail
from app.services.routing import RoutingService

router = APIRouter()


@lru_cache(maxsize=1)
def get_routing_service() -> RoutingService:
    return RoutingService(get_settings())


@router.get("/workflows", response_model=list[WorkflowDetail])
async def list_workflows(
    service: RoutingService = Depends(get_routing_service),
) -> list[WorkflowDetail]:
    """Return all 4 workflow templates with resolved nodes and edges."""
    workflows = service.get_workflows()
    result = []
    for wf in workflows:
        detail = service.resolve_workflow_detail(wf["id"])
        if detail:
            result.append(WorkflowDetail(**detail))
    return result


@router.get("/workflows/{workflow_id}", response_model=WorkflowDetail)
async def get_workflow(
    workflow_id: str,
    service: RoutingService = Depends(get_routing_service),
) -> WorkflowDetail:
    """Return a single workflow with nodes and edges resolved."""
    detail = service.resolve_workflow_detail(workflow_id)
    if detail is None:
        raise HTTPException(status_code=404, detail=f"Workflow not found: {workflow_id}")
    return WorkflowDetail(**detail)
