from __future__ import annotations

from fastapi.testclient import TestClient

from app.core.config import get_settings
from app.main import app
from app.services.skill_index import SkillIndexService
from app.services.workflows import WORKFLOW_TEMPLATES


client = TestClient(app)


def test_health_endpoint() -> None:
    response = client.get("/api/health")

    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "ok"
    assert body["skills_count"] == 81
    assert body["routing_rules_count"] == 48
    assert body["graph_code_entries"] == 60
    assert body["skill_doctor_error_count"] == 0


def test_skills_endpoint_returns_catalog() -> None:
    response = client.get("/api/skills", params={"q": "brand", "limit": 5})

    assert response.status_code == 200
    body = response.json()
    assert body["total"] >= 1
    assert len(body["skills"]) <= 5


def test_route_intent_endpoint_routes_operations_intent() -> None:
    response = client.post(
        "/api/route-intent",
        json={"intent": "PPC ACOS and listing optimization for Amazon operations"},
    )

    assert response.status_code == 200
    assert response.json()["workflow_id"] == "operations_optimization"
    assert response.json()["status"] == "matched"


def test_route_intent_endpoint_does_not_default_when_unmatched() -> None:
    response = client.post(
        "/api/route-intent",
        json={"intent": "Need help planning the office seating chart"},
    )

    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "unmatched"
    assert body["workflow_id"] == ""
    assert body["confidence"] < 0.3
    assert body["entry_skills"] == []


def test_route_intent_endpoint_marks_equal_matches_as_ambiguous() -> None:
    response = client.post(
        "/api/route-intent",
        json={"intent": "Need PPC and inventory decisions"},
    )

    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "ambiguous"
    assert body["workflow_id"] == ""
    assert body["entry_skills"] == []


def test_workflow_template_nodes_exist_in_skill_catalog() -> None:
    skill_index = SkillIndexService(get_settings())
    catalog_names = {skill.name for skill in skill_index.list_skills()}

    missing_nodes = {
        workflow.id: sorted(set(workflow.nodes) - catalog_names)
        for workflow in WORKFLOW_TEMPLATES
        if set(workflow.nodes) - catalog_names
    }

    assert missing_nodes == {}


def test_routing_rules_endpoint_returns_cbec_rules() -> None:
    response = client.get("/api/routing-rules", params={"route_group": "cbec_routing"})

    assert response.status_code == 200
    body = response.json()
    assert body["total"] == 20
    assert body["rules"][0]["rule_id"].startswith("CBEC_")
    assert body["rules"][0]["from_code"]
