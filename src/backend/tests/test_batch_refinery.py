"""Contract tests for the S1 batch refinery engine & endpoints (ADR-0005)."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.database import Base, get_db
from app.main import app

client = TestClient(app)


def _setup_test_db():
    engine = create_engine("sqlite://", connect_args={"check_same_thread": False}, poolclass=StaticPool)
    testing_session = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    Base.metadata.create_all(bind=engine)

    def override_get_db():
        db = testing_session()
        try:
            yield db
        finally:
            db.close()

    app.dependency_overrides[get_db] = override_get_db
    return override_get_db


# ---------------------------------------------------------------------------
# Pure engine logic (no machine-dependent paths)
# ---------------------------------------------------------------------------


def test_find_skill_root_descends_wrappers(tmp_path: Path) -> None:
    from skills._shared.batch_refinery import find_skill_root

    deep = tmp_path / "backup" / "category" / "my-skill"
    deep.mkdir(parents=True)
    (deep / "SKILL.md").write_text("---\nname: my-skill\n---\n# body\n", encoding="utf-8")
    root = find_skill_root(tmp_path / "backup")
    assert root == deep


def test_find_skill_root_prefers_exact_name_match(tmp_path: Path) -> None:
    from skills._shared.batch_refinery import find_skill_root

    for name in ("other-skill", "my-skill"):
        d = tmp_path / "pack" / name
        d.mkdir(parents=True)
        (d / "SKILL.md").write_text(f"---\nname: {name}\n---\n", encoding="utf-8")
    root = find_skill_root(tmp_path / "pack" / "my-skill")
    assert root is not None and root.name == "my-skill"


def test_accio_stub_detection(tmp_path: Path) -> None:
    from skills._shared.batch_refinery import accio_stub_oss_url

    (tmp_path / "metadata.json").write_text(json.dumps({"oss": "https://x.test/s.zip"}), encoding="utf-8")
    (tmp_path / "README.md").write_text("# Not downloaded\nstub", encoding="utf-8")
    assert accio_stub_oss_url(tmp_path) == "https://x.test/s.zip"
    (tmp_path / "README.md").write_text("# Real skill readme with lots of content" * 40, encoding="utf-8")
    assert accio_stub_oss_url(tmp_path) is None


def test_sanitize_private_context_masks_machine_facts() -> None:
    from skills._shared.batch_refinery import sanitize_private_context

    text = "参照 /Users/pray/project/x 与 10.1.2.3，电话 13912345678，域名 workflow.sagegogo.com"
    cleaned, actions = sanitize_private_context(text)
    assert "/Users/pray" not in cleaned
    assert "10.1.2.3" not in cleaned
    assert "13912345678" not in cleaned
    assert "workflow.sagegogo.com" not in cleaned
    assert actions


def test_auto_verdict_rules_migration_and_rewrite() -> None:
    from skills._shared.batch_refinery import auto_verdict_rules

    rules = [
        {"rule_code": "R001", "rule_text": "输出不得超过 5000 字符"},
        {"rule_code": "R002", "rule_text": "每天至少复盘 3 次数据"},
        {"rule_code": "R003", "rule_text": "完全无关且被删除的约束条款"},
    ]
    normalized = "必须控制长度，输出不得超过 5000 字符。\n频次要求：每天至少复盘 3 次数据，并形成记录。"
    verdicts = auto_verdict_rules(rules, normalized)
    assert verdicts[0]["disposition"] == "MIGRATED"
    assert verdicts[1]["disposition"] in ("MIGRATED", "REWRITTEN")
    assert verdicts[2]["disposition"] == "UNRESOLVED"
    assert all(v["disposition"] != "DROPPED" for v in verdicts)


def test_synthesize_positive_queries_minimum_count() -> None:
    from skills._shared.batch_refinery import synthesize_positive_queries

    fm = {"description": "竞品评论分析。触发词：评论分析、VOC、竞品评论。"}
    qs = synthesize_positive_queries("demo-skill", fm, "# 使用场景\n- 亚马逊评论挖掘\n")
    assert len(qs) >= 3
    assert all(len(q) >= 12 for q in qs)


def test_score_ambiguous_candidate_rewards_structure(tmp_path: Path) -> None:
    from skills._shared.batch_refinery import score_ambiguous_candidate

    skill = tmp_path / "cand"
    skill.mkdir()
    (skill / "SKILL.md").write_text(
        "---\nname: cand\nversion: '1.0.0'\ncomplexity: standard\ndescription: 测试技能。触发词：测试、演示。当用户提及演示时使用。\n"
        "when_not_to_use:\n  - 无关闲聊\n---\n\n# 演示\n\n## 输入\n\n- 数据\n\n## 输出\n\n- 结果不得超过 100 字符\n",
        encoding="utf-8",
    )
    (skill / "README.md").write_text("# cand\n", encoding="utf-8")
    res = score_ambiguous_candidate(skill, "cand")
    assert 0 <= res["composite"] <= 100
    assert res["breakdown"]["structure"] > 0


# ---------------------------------------------------------------------------
# API shapes
# ---------------------------------------------------------------------------


def test_batch_preview_endpoint_shape() -> None:
    _setup_test_db()
    resp = client.get("/api/refinery/batch/preview?source=all")
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert "counts" in data and "items" in data
    for key in ("total", "resolved", "accio_downloadable"):
        assert key in data["counts"]


def test_batch_status_endpoint_shape() -> None:
    _setup_test_db()
    resp = client.get("/api/refinery/batch/status")
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert "waves" in data and "funnel" in data and "promotion_ready" in data


def test_ambiguous_endpoint_shape() -> None:
    _setup_test_db()
    resp = client.get("/api/refinery/ambiguous?limit=3")
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert "items" in data and "total" in data
    for item in data["items"]:
        assert "candidates" in item and "winner_index" in item and "confidence" in item


def test_ambiguous_verdict_rejects_unknown_name() -> None:
    _setup_test_db()
    resp = client.post("/api/refinery/ambiguous/no-such-skill-xyz/verdict", json={})
    assert resp.status_code == 400


def test_batch_run_rejects_overlimit() -> None:
    _setup_test_db()
    resp = client.post("/api/refinery/batch/run", json={"source": "governed", "limit": 999})
    assert resp.status_code == 422
