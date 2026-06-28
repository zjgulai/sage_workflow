from __future__ import annotations

from functools import lru_cache

from fastapi import APIRouter, Depends, HTTPException, Query

from app.core.config import Settings, get_settings
from app.schemas.skill import (
    HealthResponse,
    RouteIntentRequest,
    RouteIntentResponse,
    RoutingRulesResponse,
    SkillCatalogResponse,
    SkillSummary,
    WorkflowTemplate,
)
from app.services.project_health import ProjectHealthService
from app.services.routing_rules import RoutingRulesService
from app.services.skill_index import SkillIndexService
from app.services.workflows import WorkflowService

router = APIRouter()


@lru_cache(maxsize=1)
def get_skill_service() -> SkillIndexService:
    return SkillIndexService(get_settings())


@lru_cache(maxsize=1)
def get_workflow_service() -> WorkflowService:
    return WorkflowService(get_skill_service())


@lru_cache(maxsize=1)
def get_routing_rules_service() -> RoutingRulesService:
    return RoutingRulesService(get_settings())


@router.get("/health", response_model=HealthResponse)
async def health(
    settings: Settings = Depends(get_settings),
    skill_service: SkillIndexService = Depends(get_skill_service),
    routing_rules_service: RoutingRulesService = Depends(get_routing_rules_service),
) -> HealthResponse:
    return ProjectHealthService(
        settings=settings,
        skill_index=skill_service,
        routing_rules=routing_rules_service,
    ).get_health()


@router.get("/skills", response_model=SkillCatalogResponse)
async def list_skills(
    q: str | None = Query(default=None, description="Case-insensitive search term."),
    tech_type: str | None = Query(default=None),
    complexity: str | None = Query(default=None),
    limit: int = Query(default=48, ge=1, le=250),
    service: SkillIndexService = Depends(get_skill_service),
) -> SkillCatalogResponse:
    skills = service.list_skills(q=q, tech_type=tech_type, complexity=complexity)
    return SkillCatalogResponse(total=len(skills), skills=skills[:limit])


@router.get("/skills/{name}", response_model=SkillSummary)
async def get_skill(
    name: str,
    service: SkillIndexService = Depends(get_skill_service),
) -> SkillSummary:
    skill = service.get_skill(name)
    if skill is None:
        raise HTTPException(status_code=404, detail=f"Skill not found: {name}")
    return skill


@router.get("/workflows", response_model=list[WorkflowTemplate])
async def list_workflows(
    service: WorkflowService = Depends(get_workflow_service),
) -> list[WorkflowTemplate]:
    return service.list_templates()


@router.get("/routing-rules", response_model=RoutingRulesResponse)
async def list_routing_rules(
    route_group: str | None = Query(default=None),
    service: RoutingRulesService = Depends(get_routing_rules_service),
) -> RoutingRulesResponse:
    return service.list_rules(route_group=route_group)


@router.post("/route-intent", response_model=RouteIntentResponse)
async def route_intent(
    request: RouteIntentRequest,
    service: WorkflowService = Depends(get_workflow_service),
) -> RouteIntentResponse:
    return service.route_intent(request.intent)
