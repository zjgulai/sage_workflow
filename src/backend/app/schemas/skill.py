from __future__ import annotations

from pydantic import BaseModel, Field


class HealthResponse(BaseModel):
    status: str
    repository_root: str
    skills_structure_path: str


class SkillSummary(BaseModel):
    name: str
    business_domain: str
    tech_type: str
    description: str
    core_function: str
    input: str
    output: str
    related_skills: list[str]
    ecommerce_scenarios: list[str]
    complexity: str
    quick_tip: str


class SkillCatalogResponse(BaseModel):
    total: int
    skills: list[SkillSummary]


class WorkflowTemplate(BaseModel):
    id: str
    name: str
    domain: str
    business_goal: str
    required_inputs: list[str]
    nodes: list[str]
    recommended_outputs: list[str]


class RouteIntentRequest(BaseModel):
    intent: str = Field(min_length=2, max_length=500)


class RouteIntentResponse(BaseModel):
    workflow_id: str
    confidence: float = Field(ge=0.0, le=1.0)
    reason: str
    entry_skills: list[str]
    next_steps: list[str]
