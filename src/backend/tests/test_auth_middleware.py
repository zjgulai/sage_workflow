from __future__ import annotations

from fastapi.testclient import TestClient

from app.main import app


client = TestClient(app)


def test_protected_api_without_token_returns_401(monkeypatch) -> None:
    monkeypatch.delenv("LUTE_TESTING", raising=False)

    response = client.get("/api/workspaces/")

    assert response.status_code == 401
    assert response.json()["success"] is False
