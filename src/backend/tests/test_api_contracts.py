from __future__ import annotations

from fastapi.testclient import TestClient

from app.main import app


client = TestClient(app)


def test_root_endpoint() -> None:
    response = client.get("/")
    assert response.status_code == 200
    assert response.json()["service"] == "lute-starlink-api"


def test_home_stats_endpoint() -> None:
    response = client.get("/api/home/stats")
    assert response.status_code == 200
    body = response.json()
    assert body["total_skills"] >= 1
    assert isinstance(body["by_domain"], list)
    assert isinstance(body["by_complexity"], list)


def test_home_domains_endpoint() -> None:
    response = client.get("/api/home/domains")
    assert response.status_code == 200
    body = response.json()
    assert len(body) >= 1
    assert body[0].get("name")
    assert body[0].get("color")


def test_skills_endpoint_returns_all() -> None:
    response = client.get("/api/skills")
    assert response.status_code == 200
    body = response.json()
    assert body["total"] >= 1
    assert len(body["skills"]) >= 1


def test_skills_endpoint_with_search() -> None:
    response = client.get("/api/skills", params={"search": "brand"})
    assert response.status_code == 200
    body = response.json()
    assert body["total"] >= 1


def test_skills_endpoint_filter_by_domain() -> None:
    response = client.get("/api/skills", params={"domain": "跨境电商"})
    assert response.status_code == 200
    body = response.json()
    assert body["total"] >= 1


def test_get_single_skill() -> None:
    response = client.get("/api/skills/bm-brand-voice-extractor")
    assert response.status_code == 200
    assert response.json()["name"] == "bm-brand-voice-extractor"


def test_get_skill_not_found() -> None:
    response = client.get("/api/skills/nonexistent-skill")
    assert response.status_code == 404


def test_skills_hubs_endpoint() -> None:
    response = client.get("/api/skills/hubs")
    assert response.status_code == 200
    body = response.json()
    # There should be at least one Orchestrator hub
    assert isinstance(body, list)


def test_workflows_endpoint_returns_four() -> None:
    response = client.get("/api/workflows")
    assert response.status_code == 200
    body = response.json()
    assert len(body) == 4


def test_get_workflow_by_id() -> None:
    response = client.get("/api/workflows/product-selection")
    assert response.status_code == 200
    assert response.json()["id"] == "product-selection"


def test_get_workflow_not_found() -> None:
    response = client.get("/api/workflows/nonexistent")
    assert response.status_code == 404


def test_graph_endpoint() -> None:
    response = client.get("/api/graph")
    assert response.status_code == 200
    body = response.json()
    assert isinstance(body["nodes"], list)
    assert isinstance(body["edges"], list)


def test_graph_endpoint_filter_by_domain() -> None:
    response = client.get("/api/graph", params={"domain": "CBEC"})
    assert response.status_code == 200
    body = response.json()
    assert isinstance(body["nodes"], list)
