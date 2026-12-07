from __future__ import annotations

from functools import lru_cache

from fastapi import APIRouter, Depends, HTTPException, Query

from app.core.config import Settings, get_settings
from app.schemas.models import RouteRule, SkillCatalogResponse, SkillSummary
from app.services.routing import RoutingService
from app.services.skill_index import SkillIndexService

router = APIRouter()


@lru_cache(maxsize=1)
def get_skill_service() -> SkillIndexService:
    return SkillIndexService(get_settings())


@lru_cache(maxsize=1)
def get_routing_service() -> RoutingService:
    return RoutingService(get_settings())


@router.get("/skills", response_model=SkillCatalogResponse)
async def list_skills(
    search: str | None = Query(default=None, description="Case-insensitive search across name, description, tech_type."),
    domain: str | None = Query(default=None, description="Filter by business_domain"),
    tech_type: str | None = Query(default=None, description="Filter by tech_type"),
    complexity: str | None = Query(default=None, description="Filter by complexity (minimal/standard/complex)"),
    page: int = Query(default=1, ge=1, description="Page number"),
    page_size: int = Query(default=48, ge=1, le=250, description="Items per page"),
    sort: str = Query(default="name", description="Sort field: name, complexity, tech_type, business_domain"),
    order: str = Query(default="asc", description="Sort order: asc or desc"),
    expert_id: str | None = Query(default=None, description="Optional Sanbao expert context for scoped BM25 retrieval"),
    service: SkillIndexService = Depends(get_skill_service),
) -> SkillCatalogResponse:
    skills = service.list_skills(
        search=search,
        domain=domain,
        tech_type=tech_type,
        complexity=complexity,
        page=page,
        page_size=page_size,
        sort=sort,
        order=order,
        expert_id=expert_id,
    )
    total = service.count_skills(
        search=search,
        domain=domain,
        tech_type=tech_type,
        complexity=complexity,
        expert_id=expert_id,
    )
    return SkillCatalogResponse(total=total, skills=skills)


@router.get("/skills/hubs", response_model=list[SkillSummary])
async def list_hubs(
    service: SkillIndexService = Depends(get_skill_service),
) -> list[SkillSummary]:
    return service.get_hubs()


@router.get("/skills/{name}", response_model=SkillSummary)
async def get_skill(
    name: str,
    service: SkillIndexService = Depends(get_skill_service),
) -> SkillSummary:
    skill = service.get_skill(name)
    if skill is None:
        raise HTTPException(status_code=404, detail=f"Skill not found: {name}")
    return skill


@router.get("/skills/{name}/routes", response_model=list[RouteRule])
async def get_skill_routes(
    name: str,
    service: RoutingService = Depends(get_routing_service),
) -> list[RouteRule]:
    return service.get_routes_for_skill(name)
