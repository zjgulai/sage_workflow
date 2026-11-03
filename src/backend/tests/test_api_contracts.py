from __future__ import annotations

from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.database import Base, get_db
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


def test_skills_endpoint_total_is_unpaginated_count() -> None:
    response = client.get("/api/skills", params={"page": 1, "page_size": 5})
    assert response.status_code == 200
    body = response.json()
    assert len(body["skills"]) == 5
    assert body["total"] > len(body["skills"])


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


def test_operations_workflow_real_execution_consumes_uploaded_csv() -> None:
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
    workspace_id = None
    csv_text = "\n".join([
        "Name,Created at,Lineitem name,Lineitem sku,Lineitem quantity,Total,Email",
        "#1001,2026-06-01 10:00:00,Breast Pump Pro,BP-PRO,1,129.99,a@example.com",
        "#1002,2026-06-02 11:30:00,Nursing Bra,NB-01,2,59.98,b@example.com",
        "#1003,2026-06-02 14:10:00,Breast Pump Pro,BP-PRO,1,129.99,a@example.com",
    ])

    try:
        ws_response = client.post("/api/workspaces/", json={"name": "Loop 2 CSV fixture"})
        assert ws_response.status_code == 200
        workspace_id = ws_response.json()["data"]["id"]

        upload_response = client.post(
            "/api/uploads/",
            params={"workspace_id": workspace_id},
            files={"file": ("shopify-orders.csv", csv_text, "text/csv")},
        )
        assert upload_response.status_code == 200
        assert upload_response.json()["data"]["row_count"] == 3

        run_response = client.post(
            "/api/workspaces/runs",
            json={
                "workspace_id": workspace_id,
                "template_id": "operations-optimization",
                "goal": "Analyze Shopify order CSV and produce operations actions",
            },
        )
        assert run_response.status_code == 200
        run_id = run_response.json()["data"]["id"]

        execute_response = client.post(
            f"/api/workspaces/runs/{run_id}/execute",
            params={"real": "true"},
        )
        assert execute_response.status_code == 200
        execute_data = execute_response.json()["data"]
        assert execute_data["status"] == "completed"
        assert execute_data["execution_mode"] == "real"

        result_by_skill = {item["skill"]: item for item in execute_data["results"]}
        assert result_by_skill["ecom-csv-processor"]["status"] == "completed"
        assert result_by_skill["da-ecom-insights"]["status"] == "completed"
        assert result_by_skill["so-amazon-listing-optimizer"]["status"] == "skipped"

        detail_response = client.get(f"/api/workspaces/runs/{run_id}")
        assert detail_response.status_code == 200
        jobs = {
            item["skill_name"]: item
            for item in detail_response.json()["data"]["jobs"]
        }
        assert jobs["ecom-csv-processor"]["output_payload"]["row_count"] == 3
        assert (
            jobs["da-ecom-insights"]["output_payload"]["kpi_tree"]["polar_star"]["total_orders"]
            == 3
        )

        report_response = client.post("/api/reports/", params={"run_id": run_id})
        assert report_response.status_code == 200
        report = report_response.json()["data"]
        assert report["evidence"]["execution_mode"] == "real"
        assert "ecom-csv-processor" in report["evidence"]["executed_jobs"]
        assert "da-ecom-insights" in report["evidence"]["executed_jobs"]
        assert "so-amazon-listing-optimizer" in report["evidence"]["deferred_jobs"]
    finally:
        if workspace_id:
            client.delete(f"/api/workspaces/{workspace_id}")
        app.dependency_overrides.pop(get_db, None)
