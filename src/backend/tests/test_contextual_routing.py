from __future__ import annotations

from fastapi.testclient import TestClient

from app.core.config import get_settings
from app.main import app
from app.services.contextual_routing import ContextualRoutingService


client = TestClient(app)
CONTENT_ONLY_COMMENT = (
    "The original court's decision here is frankly quite shocking. I do wonder "
    "sometimes how on earth some judges got to be appointed."
)


def test_general_content_only_input_requires_clarification(monkeypatch) -> None:
    def unexpected_llm_call(_query: str):
        raise AssertionError("content-only general input must not reach the LLM")

    monkeypatch.setattr(
        "app.services.routing.route_intent_with_llm", unexpected_llm_call
    )
    response = client.get(
        "/api/chat/route-intent",
        params={
            "query": CONTENT_ONLY_COMMENT,
            "workflow_context": "general",
            "use_llm": "true",
        },
    )
    assert response.status_code == 200
    data = response.json()["data"]
    assert data["decision"] == "clarify"
    assert data["needs_clarification"] is True
    assert data["suggested_skills"] == []
    assert data["source"] == "context_policy"


def test_selected_voc_context_routes_content_only_input_to_single_post() -> None:
    response = client.get(
        "/api/chat/route-intent",
        params={
            "query": CONTENT_ONLY_COMMENT,
            "workflow_context": "voc-comment-analysis",
            "use_llm": "false",
        },
    )
    assert response.status_code == 200
    data = response.json()["data"]
    assert data["decision"] == "route"
    assert data["needs_clarification"] is False
    assert data["runtime_stage"] == "candidate"
    assert data["suggested_skills"][0]["name"] == (
        "voc-single-post-intelligence-mining"
    )
    assert data["source"] == "context_policy"


def test_explicit_single_comment_request_can_route_from_general_context() -> None:
    response = client.get(
        "/api/chat/route-intent",
        params={
            "query": "Please analyze this comment: the decision is shocking.",
            "workflow_context": "general",
            "use_llm": "false",
        },
    )
    assert response.status_code == 200
    data = response.json()["data"]
    assert data["decision"] == "route"
    assert data["suggested_skills"][0]["name"] == (
        "voc-single-post-intelligence-mining"
    )


def test_selected_voc_context_uses_explicit_batch_signal() -> None:
    response = client.get(
        "/api/chat/route-intent",
        params={
            "query": "请分析这批量评论并总结主要问题。",
            "workflow_context": "voc-comment-analysis",
            "use_llm": "false",
        },
    )
    assert response.status_code == 200
    data = response.json()["data"]
    assert data["suggested_skills"][0]["name"] == "da-voc-sentiment-analyzer"
    assert data["matched_keywords"] == ["批量评论"]


def test_equal_strength_voc_signals_require_clarification() -> None:
    service = ContextualRoutingService(get_settings())
    decision = service.decide(
        "请分析跨平台的批量评论。", "voc-comment-analysis"
    )
    assert decision.action == "clarify"
    assert decision.reason == "ambiguous_context_signals"
    assert decision.selected_skill is None


def test_unknown_context_is_rejected_by_api_contract() -> None:
    response = client.get(
        "/api/chat/route-intent",
        params={"query": CONTENT_ONLY_COMMENT, "workflow_context": "unknown"},
    )
    assert response.status_code == 422


def test_discovery_evaluator_and_backend_contextual_routing_parity() -> None:
    """Ensure layout/scripts/evaluate_skill_discovery.py and ContextualRoutingService produce identical decisions."""
    import importlib.util
    import sys

    settings = get_settings()
    repo_root = settings.repository_root
    scripts_dir = str(repo_root / "layout" / "scripts")
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)

    spec = importlib.util.spec_from_file_location(
        "evaluate_skill_discovery",
        repo_root / "layout" / "scripts" / "evaluate_skill_discovery.py",
    )
    assert spec and spec.loader
    eval_mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(eval_mod)

    registry = eval_mod.load_yaml(settings.skill_runtime_registry_path)
    raw_policy = eval_mod.load_yaml(settings.discovery_contexts_path)
    eval_policy = eval_mod.validate_context_policy(raw_policy, set(registry["skills"]))
    service = ContextualRoutingService(settings)

    # Collect all real and fixture benchmark cases plus edge cases
    active_bm = eval_mod.load_yaml(repo_root / "layout" / "benchmarks" / "skill-discovery-benchmark.yaml")
    fixture_bm = eval_mod.load_yaml(repo_root / "layout" / "benchmarks" / "voc-comment-analysis-fixtures.yaml")

    probe_inputs: list[tuple[str, str]] = [
        (case["query"], case.get("interaction_context", "general"))
        for case in [*active_bm.get("cases", []), *fixture_bm.get("cases", [])]
    ] + [
        (CONTENT_ONLY_COMMENT, "general"),
        (CONTENT_ONLY_COMMENT, "voc-comment-analysis"),
        ("请分析跨平台的批量评论。", "voc-comment-analysis"),
        ("帮我分析广告 ROAS 下降原因", "general"),
    ]

    for query, ctx in probe_inputs:
        be_dec = service.decide(query, ctx)
        ev_dec = eval_mod.resolve_context_decision(query, ctx, eval_policy)
        assert be_dec.action == ev_dec["action"], f"Action mismatch on ({ctx}, {query})"
        assert be_dec.selected_skill == ev_dec["preferred_skill"], f"Skill mismatch on ({ctx}, {query})"
        assert be_dec.reason == ev_dec["reason"], f"Reason mismatch on ({ctx}, {query})"
        assert list(be_dec.matched_signals) == list(ev_dec["matched_signals"]), f"Signals mismatch on ({ctx}, {query})"
        assert list(be_dec.candidate_scope) == list(ev_dec["candidate_scope"]), f"Scope mismatch on ({ctx}, {query})"
