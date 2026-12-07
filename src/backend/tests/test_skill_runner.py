"""Tests for SkillRunner execution engine."""
from pathlib import Path

import pytest
from app.services.skill_runner import SkillRunner, ExecutionResult

SKILLS_ROOT = str(Path(__file__).resolve().parents[3] / "skills")  # repo_root/skills, portable across CI


@pytest.fixture
def runner():
    return SkillRunner(skills_root=SKILLS_ROOT)


def test_execute_existing_deterministic_skill(runner):
    result = runner.execute("kee-anchor-based-text-splitter", {
        "content": "C1: Intro. C2: Methods.",
        "anchors": [{"text": "C1:"}, {"text": "C2:"}],
    }, enforce_registry=False)
    assert result.status == "completed"
    assert "chunks" in result.output or "result" in result.output


def test_execute_skill_not_found(runner):
    result = runner.execute("nonexistent-skill", {})
    assert result.status == "skipped"


def test_execute_semantic_bucketer(runner):
    result = runner.execute("kee-semantic-bucketer", {
        "skus": [
            {"id": "1", "tags": ["电商", "选品"]},
            {"id": "2", "tags": ["电商", "选品", "Listing"]},
            {"id": "3", "tags": ["供应链", "库存"]},
        ],
        "threshold": 0.3,
    }, enforce_registry=False)
    assert result.status == "completed"


def test_execute_cross_border_selection(runner):
    result = runner.execute("cross-border-product-selection", {
        "asin_list": ["B0EXAMPLE1", "B0EXAMPLE2"],
    }, enforce_registry=False)
    assert result.status == "completed"


def test_execute_chain(runner):
    results = runner.execute_chain(
        ["kee-anchor-based-text-splitter", "kee-semantic-bucketer"],
        {
            "content": "C1: A. C2: B.",
            "anchors": [{"text": "C1:"}, {"text": "C2:"}],
            "skus": [{"id": "1", "tags": ["A", "B"]}],
        },
        enforce_registry=False,
    )
    assert len(results) == 2
    assert results[0].status == "completed"


def test_execution_result_to_dict():
    r = ExecutionResult(skill_name="test", status="completed", output={"result": "ok"}, duration_ms=100.0)
    d = r.to_dict()
    assert d["skill_name"] == "test"
    assert d["status"] == "completed"
    assert d["output"] == {"result": "ok"}
    assert d["duration_ms"] == 100.0


def test_execute_voc_sentiment(runner):
    result = runner.execute("da-voc-sentiment-analyzer", {
        "reviews": [
            {"text": "产品质量很好", "rating": 5},
            {"text": "物流太慢", "rating": 2},
            {"text": "一般般", "rating": 3},
        ],
    })
    assert result.status == "completed"


def test_execute_supplier_evaluator(runner):
    result = runner.execute("scm-supplier-evaluator", {
        "supplier": {
            "name": "Test Factory",
            "quality_capability": 8,
            "production_capacity": 7,
            "price_competitiveness": 6,
            "delivery_reliability": 8,
            "certification_compliance": 7,
            "financial_stability": 6,
            "communication": 5,
        },
    }, enforce_registry=False)
    assert result.status == "completed"


# ── S5 Runtime Registry Enforcement & Negative Authorization Tests ─────────


def test_registry_enforces_unknown_skill_blocked(runner):
    result = runner.execute("nonexistent-skill", {}, enforce_registry=True)
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "unknown_skill"


def test_registry_enforces_unclassified_default_fail_closed_skill_blocked(tmp_path):
    import yaml

    reg_path = Path(SKILLS_ROOT).parent / "layout" / "skill_runtime_registry.yaml"
    data = yaml.safe_load(reg_path.read_text(encoding="utf-8"))
    entry = data["skills"]["bm-brand-voice-extractor"]
    entry["runtime"]["declaration_sources"] = {
        field: "default_fail_closed" for field in SkillRunner.REQUIRED_POLICY_FIELDS
    }
    custom_reg = tmp_path / "skill_runtime_registry.yaml"
    custom_reg.write_text(yaml.safe_dump(data), encoding="utf-8")

    drifted_runner = SkillRunner(skills_root=SKILLS_ROOT, registry_path=custom_reg)
    result = drifted_runner.execute("bm-brand-voice-extractor", {}, enforce_registry=True)
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "default_fail_closed"


def test_registry_enforced_execution_accepts_legal_input_and_grants(runner):
    result = runner.execute(
        "kee-anchor-based-text-splitter",
        {
            "params": {
                "content": "C1: Intro. C2: Methods.",
                "anchors": [{"text": "C1:"}, {"text": "C2:"}],
            }
        },
        enforce_registry=True,
        approval_granted=True,
        granted_tools={"filesystem.read", "filesystem.write"},
        allow_side_effects={"local_file_write"},
    )
    assert result.status == "completed"
    assert "chunks" in result.output


def test_registry_enforces_approval_missing_blocked(runner):
    # da-social-sentiment-tracker has complete policy with approval_required=True
    result = runner.execute("da-social-sentiment-tracker", {"records": []})
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "approval_missing"


def test_registry_enforces_network_access_denied_blocked(runner):
    # Even with approval_granted=True, restricted network requires allow_network=True
    result = runner.execute(
        "da-social-sentiment-tracker",
        {"records": []},
        approval_granted=True,
    )
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "network_access_denied"


def test_registry_enforces_unauthorized_tools_blocked(runner):
    # With approval and network allowed, missing granted_tools must block
    result = runner.execute(
        "da-social-sentiment-tracker",
        {"records": []},
        approval_granted=True,
        allow_network=True,
        granted_tools={"filesystem.read"},
    )
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "unauthorized_tools"


def test_registry_enforces_unauthorized_side_effects_blocked(runner):
    result = runner.execute(
        "da-social-sentiment-tracker",
        {"records": []},
        approval_granted=True,
        allow_network=True,
        granted_tools={
            "filesystem.read",
            "filesystem.write",
            "http.reddit-api",
            "http.twitter-api",
        },
        allow_side_effects={"local_file_write"},
    )
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "unauthorized_side_effects"


def test_registry_enforces_input_schema_violation_blocked(runner):
    # da-voc-sentiment-analyzer is low risk, no approval, no network, but requires 'reviews'
    result = runner.execute("da-voc-sentiment-analyzer", {"wrong_field": 123})
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "input_contract_violation"


def test_registry_enforces_skill_sha256_drift_blocked(tmp_path):
    import yaml
    from pathlib import Path

    reg_path = Path(SKILLS_ROOT).parent / "layout" / "skill_runtime_registry.yaml"
    data = yaml.safe_load(reg_path.read_text(encoding="utf-8"))
    data["skills"]["da-voc-sentiment-analyzer"]["provenance"]["skill_sha256"] = "0" * 64
    custom_reg = tmp_path / "skill_runtime_registry.yaml"
    custom_reg.write_text(yaml.safe_dump(data), encoding="utf-8")

    drifted_runner = SkillRunner(skills_root=SKILLS_ROOT, registry_path=custom_reg)
    result = drifted_runner.execute(
        "da-voc-sentiment-analyzer",
        {"reviews": [{"text": "good", "rating": 5}]},
    )
    assert result.status == "blocked"
    assert result.policy_verdict["reason"] == "skill_sha256_drift"
