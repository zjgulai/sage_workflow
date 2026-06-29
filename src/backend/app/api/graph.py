from __future__ import annotations

from functools import lru_cache

from fastapi import APIRouter, Depends, Query

from app.core.config import Settings, get_settings
from app.schemas.models import GraphData
from app.services.graph_data import GraphDataService

router = APIRouter()


@lru_cache(maxsize=1)
def get_graph_service() -> GraphDataService:
    return GraphDataService(get_settings())


@router.get("/graph", response_model=GraphData)
async def get_graph(
    domain: str | None = Query(
        default=None,
        description="Filter by graph domain: CBEC_CROSS_BORDER, CBEC_SKILLS, ECOMMERCE_OPERATION, KNOWLEDGE_ENGINEERING",
    ),
    service: GraphDataService = Depends(get_graph_service),
) -> GraphData:
    """Return graph nodes and edges, optionally filtered by domain."""
    data = service.load_graph_data(domain=domain)
    return GraphData(**data)
