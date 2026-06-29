from __future__ import annotations

from functools import lru_cache

from fastapi import APIRouter, Depends

from app.core.config import Settings, get_settings
from app.schemas.models import DomainInfo, HomeStats
from app.services.skill_index import SkillIndexService

router = APIRouter()


@lru_cache(maxsize=1)
def get_skill_service() -> SkillIndexService:
    return SkillIndexService(get_settings())


@router.get("/home/stats", response_model=HomeStats)
async def home_stats(
    service: SkillIndexService = Depends(get_skill_service),
) -> HomeStats:
    return service.get_stats()


@router.get("/home/domains", response_model=list[DomainInfo])
async def home_domains(
    service: SkillIndexService = Depends(get_skill_service),
) -> list[DomainInfo]:
    return service.get_domains()


@router.get("/health")
def health_check():
    """Health check endpoint that also verifies data files."""
    s = get_settings()
    files = {
        "skills_csv": s.skills_structure_path.exists(),
        "routing_yaml": s.routing_rules_path.exists(),
        "master_index": s.master_index_path.exists(),
        "graph_nodes": s.graph_node_map_path.exists(),
        "graph_edges": s.graph_edge_map_path.exists(),
    }
    all_ok = all(files.values())
    skill_service = SkillIndexService(s)
    return {
        "status": "healthy" if all_ok else "degraded",
        "version": "1.0.0",
        "phase": "4",
        "files": files,
        "skills_count": len(skill_service.list_skills()) if all_ok else 0,
    }
