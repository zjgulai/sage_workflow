from __future__ import annotations

from fastapi.testclient import TestClient

from app.main import app


client = TestClient(app)


def test_health_endpoint() -> None:
    response = client.get("/api/health")

    assert response.status_code == 200
    assert response.json()["status"] == "ok"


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
