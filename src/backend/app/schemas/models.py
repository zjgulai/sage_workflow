from __future__ import annotations

from pydantic import BaseModel, Field


# ── Skill Models ──────────────────────────────────────────────────────────────

class SkillSummary(BaseModel):
    """Full skill record from CSV."""
    name: str
    business_domain: str
    tech_type: str
    description: str
    core_function: str
    input: str
    output: str
    use_cases: str
    related_skills: list[str]
    ecommerce_scenarios: str
    complexity: str
    dependencies: str
    compatibility: str
    quick_tip: str


class SkillCatalogResponse(BaseModel):
    total: int
    skills: list[SkillSummary]


# ── Domain Models ─────────────────────────────────────────────────────────────

class DomainSkill(BaseModel):
    name: str
    tech_type: str
    complexity: str


class DomainInfo(BaseModel):
    name: str
    count: int
    skills: list[DomainSkill]
    hub: str | None = None
    color: str


class DomainStat(BaseModel):
    name: str
    count: int


class ComplexityStat(BaseModel):
    level: str
    count: int


class HomeStats(BaseModel):
    total_skills: int
    total_hubs: int
    total_routes: int
    total_workflows: int
    by_domain: list[DomainStat]
    by_complexity: list[ComplexityStat]


# ── Workflow Models ───────────────────────────────────────────────────────────

class WorkflowNodeSkill(BaseModel):
    name: str
    tech_type: str
    complexity: str
    description: str


class WorkflowNode(BaseModel):
    id: str
    skill: str
    description: str


class WorkflowEdge(BaseModel):
    source: str
    target: str
    condition: str
    rule_id: str


class WorkflowDetail(BaseModel):
    id: str
    name: str
    description: str
    domain: str
    icon: str
    color: str
    entry_skill: str
    skills: list[str]
    route_rule_ids: list[str]
    nodes: list[WorkflowNode] = []
    edges: list[WorkflowEdge] = []


# ── Routing Rule Models ───────────────────────────────────────────────────────

class RouteRule(BaseModel):
    rule_id: str
    route_group: str
    from_code: str
    from_skill: str | None = None
    to_code: str
    to_skill: str | None = None
    condition: str
    threshold: float
    priority: int
    fallback: str
    conflict_codes: list[str]
    description: str


# ── Graph Models ──────────────────────────────────────────────────────────────

class GraphNode(BaseModel):
    id: str
    name: str
    domain: str
    tech_type: str
    complexity: str
    in_degree: int = 0
    out_degree: int = 0
    role: str = ""


class GraphEdge(BaseModel):
    source: str
    target: str
    dep_type: str = ""
    rule_id: str = ""


class GraphData(BaseModel):
    nodes: list[GraphNode]
    edges: list[GraphEdge]
