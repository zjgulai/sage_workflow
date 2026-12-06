from __future__ import annotations

from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.auth import create_access_token
from app.core.database import Base, get_db
from app.main import app

client = TestClient(app)


def test_protected_api_without_token_returns_401(monkeypatch) -> None:
    monkeypatch.delenv("LUTE_TESTING", raising=False)

    response = client.get("/api/workspaces/")

    assert response.status_code == 401
    assert response.json()["success"] is False


def test_public_storefront_and_sanbao_market_endpoints_accessible_without_auth(monkeypatch) -> None:
    monkeypatch.delenv("LUTE_TESTING", raising=False)

    public_paths = (
        "/api/presets",
        "/api/lifecycle",
        "/api/lifecycle/routing",
        "/api/home/diagnostics",
        "/api/market/skills",
        "/api/market/v1/skills.json",
        "/api/market/v1/presets.json",
        "/api/market/v1/skills/cbec-customer-voice-analyzer/SKILL.md",
    )
    for path in public_paths:
        resp = client.get(path)
        assert resp.status_code == 200, f"Expected 200 without auth on {path}, got {resp.status_code}"


def test_workspace_tenant_isolation_blocks_other_user(monkeypatch) -> None:
    monkeypatch.delenv("LUTE_TESTING", raising=False)

    engine = create_engine(
        "sqlite://",
        connect_args={"check_same_thread": False},
        poolclass=StaticPool,
    )
    testing_session = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    Base.metadata.create_all(bind=engine)

    def override_get_db():
        db = testing_session()
        try:
            yield db
        finally:
            db.close()

    app.dependency_overrides[get_db] = override_get_db
    try:
        token_alice = create_access_token({"sub": "user-alice"})
        token_bob = create_access_token({"sub": "user-bob"})

        create_resp = client.post(
            "/api/workspaces/",
            json={"name": "Alice Private Workspace"},
            headers={"Authorization": f"Bearer {token_alice}"},
        )
        assert create_resp.status_code == 200
        ws_id = create_resp.json()["data"]["id"]

        # Bob cannot read or delete Alice's workspace
        bob_get = client.get(
            f"/api/workspaces/{ws_id}",
            headers={"Authorization": f"Bearer {token_bob}"},
        )
        assert bob_get.status_code == 403

        bob_del = client.delete(
            f"/api/workspaces/{ws_id}",
            headers={"Authorization": f"Bearer {token_bob}"},
        )
        assert bob_del.status_code == 403

        # Alice sees her workspace; Bob's workspace list excludes Alice's
        bob_list = client.get(
            "/api/workspaces/",
            headers={"Authorization": f"Bearer {token_bob}"},
        )
        assert bob_list.status_code == 200
        assert all(w["id"] != ws_id for w in bob_list.json()["data"])
    finally:
        app.dependency_overrides.pop(get_db, None)
