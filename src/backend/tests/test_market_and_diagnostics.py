"""Contract & boundary tests for Sanbao Market V1/V2 protocol and real diagnostics."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

from fastapi.testclient import TestClient

from app.main import app
from app.services.market_compiler import (
    MAX_BUNDLE_FILE_CHARS,
    MAX_BUNDLE_FILES,
    MAX_BUNDLE_TOTAL_CHARS,
    MAX_COMPILED_MD_CHARS,
    SKILL_ID_RE,
    SKILL_INSTALL_PATH_RE,
    check_sovereignty_leaks,
)
from app.services.skill_runner import SkillRunner

client = TestClient(app)


def test_sanbao_market_v1_catalog_wire_contract() -> None:
    resp = client.get(
        "/api/market/v1/skills.json",
        headers={
            "X-Forwarded-Proto": "https",
            "X-Forwarded-Host": "workflow.sagegogo.com",
        },
    )
    assert resp.status_code == 200
    payload = resp.json()
    assert payload["adapter"] == "generic-skill-catalog-v1"
    assert payload["total"] == 259
    assert payload["source_url"] == "https://workflow.sagegogo.com/api/market/v1/skills.json"

    v1_required_keys = {
        "id", "slug", "name", "displayName", "summary", "description", "category",
        "author", "version", "trust", "installable", "skillMdUrl", "bundleUrl",
    }
    for item in payload["skills"]:
        assert v1_required_keys <= set(item)
        assert SKILL_ID_RE.match(item["id"])
        assert not item["id"].endswith("-")
        assert item["displayName"]
        assert item["installable"] is True
        assert item["skillMdUrl"].startswith("https://workflow.sagegogo.com/api/market/v1/skills/")
        assert item["skillMdUrl"].endswith("/SKILL.md")
        assert item["compiled_md_chars"] <= MAX_COMPILED_MD_CHARS
        assert 1 <= item["bundle_file_count"] <= MAX_BUNDLE_FILES
        assert item["bundle_total_chars"] <= MAX_BUNDLE_TOTAL_CHARS

    # T9: 8 个 workflow-* 编排条目走 preset 安装，不带专家包
    workflows = [item for item in payload["skills"] if item.get("kind") == "workflow"]
    assert len(workflows) == 8, "编排条目应恰为 8 条 kind=workflow"
    for item in workflows:
        assert item["presetUrl"] == "/api/market/v1/presets.json"
        assert item["expertBundleUrl"] is None
        assert item["category"] == "工作流编排"


def test_sanbao_compiled_skill_md_and_bundle_zip_bounds() -> None:
    # `lute-skills-creator` has 32 raw files in repo; compiled bundle must trim to <= 16 UTF-8 files
    md_resp = client.get("/api/market/v1/skills/lute-skills-creator/SKILL.md")
    assert md_resp.status_code == 200
    assert "text/markdown" in md_resp.headers["content-type"]
    text = md_resp.text
    assert 100 < len(text) <= MAX_COMPILED_MD_CHARS
    assert check_sovereignty_leaks(text) == []

    zip_resp = client.get("/api/market/v1/skills/lute-skills-creator/bundle.zip")
    assert zip_resp.status_code == 200
    with zipfile.ZipFile(io.BytesIO(zip_resp.content)) as zf:
        names = zf.namelist()
        assert "SKILL.md" in names
        assert 1 <= len(names) <= MAX_BUNDLE_FILES
        total_chars = 0
        for name in names:
            assert SKILL_INSTALL_PATH_RE.match(name), f"Invalid Sanbao bundle path: {name}"
            assert not name.startswith(("tests/", "eval-reports/", ".skill-meta/"))
            decoded = zf.read(name).decode("utf-8")
            assert 1 <= len(decoded) <= MAX_BUNDLE_FILE_CHARS
            total_chars += len(decoded)
        assert total_chars <= MAX_BUNDLE_TOTAL_CHARS


def test_cjk_bm25_search_works_across_skills_and_market() -> None:
    s_resp = client.get("/api/skills", params={"search": "母婴吸奶器跨平台购买决策旅程"})
    assert s_resp.status_code == 200
    top_names = [s["name"] for s in s_resp.json()["skills"][:3]]
    assert "cbec-customer-voice-analyzer" in top_names

    m_resp = client.get("/api/market/skills", params={"search": "亚马逊PPC广告ACoS优化"})
    assert m_resp.status_code == 200
    m_top = [s["id"] for s in m_resp.json()["data"][:3]]
    assert "so-amazon-ppc-analyzer" in m_top


def test_home_diagnostics_returns_live_non_mock_metrics() -> None:
    resp = client.get("/api/home/diagnostics")
    assert resp.status_code == 200
    body = resp.json()
    assert body["total_skills"] == 259
    assert body["governance"]["sanbao_market_ready"] == 259
    assert body["governance"]["io_contract_complete"] == 259
    assert body["governance"]["executable_entrypoints"] == 72
    assert body["governance"]["executable_typed_contracts"] == 72
    assert body["governance"]["executable_policy_classified"] == 72
    assert body["governance"]["executable_eval_badges"] == 72
    assert len(body["radar"]) == 6
    assert len(body["heatmap"]["domains"]) >= 6


def test_skill_runner_enforces_timeout(tmp_path: Path) -> None:
    skills_dir = tmp_path / "skills"
    slow_scripts = skills_dir / "slow-skill" / "scripts"
    slow_scripts.mkdir(parents=True)
    (slow_scripts / "core.py").write_text(
        "import time\ndef run(data=None):\n    time.sleep(1.5)\n    return {'ok': True}\n",
        encoding="utf-8",
    )
    runner = SkillRunner(skills_root=str(skills_dir))
    res = runner.execute("slow-skill", {"x": 1}, timeout_seconds=0.15, enforce_registry=False)
    assert res.status == "unknown"
    assert "TimeoutError" in res.error
    assert res.error_code == "operation-reconcile-required"


def test_sanbao_market_v2_catalog_fields_present() -> None:
    resp = client.get("/api/market/v1/skills.json")
    assert resp.status_code == 200
    payload = resp.json()
    assert payload.get("$schema") == "sanbao-market-catalog.v2"
    for item in payload["skills"]:
        assert isinstance(item.get("required_connectors"), list)
        assert isinstance(item.get("recommended_experts"), list)
        assert all(isinstance(eid, str) for eid in item["recommended_experts"])
        assert item["recommended_experts"] == [e["id"] for e in item.get("experts", [])]
        assert isinstance(item.get("experts"), list)
        badge = item.get("eval_badge") or {}
        assert isinstance(badge.get("level"), int)
        assert isinstance(badge.get("layers"), list)
        assert "routing_hit1" in badge
        assert isinstance(item.get("changelog"), list) and item["changelog"]
        assert item.get("min_sanbao_version")




def test_sanbao_market_executable_governance_coverage_meta() -> None:
    resp = client.get("/api/market/skills", params={"page_size": 10})
    assert resp.status_code == 200
    governance = resp.json()["meta"]["governance"]
    assert governance["executable_total"] == 72
    assert governance["typed_contracts"] == 72
    assert governance["policy_classified"] == 72
    assert governance["eval_badges"] == 72
    assert governance["typed_contract_pct"] == 100.0
    assert governance["policy_classified_pct"] == 100.0
    assert governance["eval_badge_pct"] == 100.0


def test_sanbao_market_v2_expert_bundle_contract() -> None:
    cat = client.get("/api/market/v1/skills.json").json()
    expert_id = None
    for item in cat["skills"]:
        if item.get("experts"):
            expert_id = item["experts"][0]["id"]
            break
    assert expert_id, "至少一位专家应拥有技能"
    resp = client.get(f"/api/market/v1/experts/{expert_id}/bundle.json")
    assert resp.status_code == 200
    payload = resp.json()
    assert payload["$schema"] == "sanbao-market-expert-bundle.v1"
    assert payload["total_skills"] >= 1
    assert isinstance(payload["required_connectors"], list)
    repo_root = Path(__file__).resolve().parents[3]
    preset_rows = json.loads((repo_root / "presets" / "preset-skills.json").read_text(encoding="utf-8"))["presets"]
    preset = next(row for row in preset_rows if row["expert_id"] == expert_id or row.get("title") == expert_id)
    soul = payload["expert"].get("soul") or {}
    assert soul["title"] == preset["title"]
    assert soul["expert_title"] == preset["expert_title"]
    assert soul["mission"] == preset["mission"]
    assert soul["principle"] == preset["principle"]
    for s in payload["skills"]:
        assert s["skillMdUrl"].endswith("/SKILL.md")
        assert s["bundleUrl"].endswith("/bundle.zip")

    missing = client.get("/api/market/v1/experts/AGT-999/bundle.json")
    assert missing.status_code == 404


def test_sanbao_market_v2_check_updates_semver() -> None:
    cat = client.get("/api/market/v1/skills.json").json()
    sample = cat["skills"][0]
    resp = client.post(
        "/api/market/v1/check-updates",
        json={"installed": [{"id": sample["id"], "version": "0.0.1"}, {"id": "no-such-skill", "version": "1.0.0"}]},
    )
    assert resp.status_code == 200
    payload = resp.json()
    assert payload["$schema"] == "sanbao-market-update-check.v1"
    assert "no-such-skill" in payload["unknown_skills"]
    hit = [u for u in payload["updates"] if u["id"] == sample["id"]]
    if tuple(int(x) for x in sample["version"].split(".")[:1]) >= (1,):
        assert hit and hit[0]["from_version"] == "0.0.1"
        assert hit[0]["to_version"] == sample["version"]
    same = client.post(
        "/api/market/v1/check-updates",
        json={"installed": [{"id": sample["id"], "version": sample["version"]}]},
    ).json()
    assert same["updates_available"] == 0

    mapping = client.post(
        "/api/market/v1/check-updates",
        json={"installed": {sample["id"]: "0.0.1", "missing-via-map": "1.0.0"}},
    ).json()
    assert "missing-via-map" in mapping["unknown_skills"]
    assert any(u["id"] == sample["id"] for u in mapping["updates"])

    sha_current = client.post(
        "/api/market/v1/check-updates",
        json={"installed": {sample["id"]: sample["compiled_md_sha256"]}},
    ).json()
    assert sha_current["updates_available"] == 0

    direct_map = client.post(
        "/api/market/v1/check-updates",
        json={sample["id"]: sample["compiled_md_sha256"], "missing-direct-map": "1.0.0"},
    ).json()
    assert direct_map["updates_available"] == 0
    assert "missing-direct-map" in direct_map["unknown_skills"]


def test_expert_scoped_skills_search_restores_seo_hub_boundary() -> None:
    query = "我们独立站要做全面SEO升级，技术、内容、竞品和多语言一起规划"
    resp = client.get("/api/skills", params={"search": query, "expert_id": "AGT-022"})
    assert resp.status_code == 200
    names = [s["name"] for s in resp.json()["skills"][:3]]
    assert names[0] == "seo-main-hub"


def test_expert_scoped_chat_route_intent_returns_expert_context() -> None:
    query = "最近 Claude Code Skills 生态有什么新技巧？帮我去重查证后整理成可实践的建议"
    resp = client.get(
        "/api/chat/route-intent",
        params={"query": query, "use_llm": "false", "expert_id": "AGT-048"},
    )
    assert resp.status_code == 200
    data = resp.json()["data"]
    assert data["expert_id"] == "AGT-048"
    assert data["suggested_skills"][0]["name"] == "lute-llm-tech-research"


def test_expert_scoped_market_search_prioritizes_scoped_catalog() -> None:
    query = "想给现有知识单元建关联，判断哪些条目应用场景相同但输出结论不一致"
    resp = client.get("/api/market/skills", params={"search": query, "expert_id": "AGT-048"})
    assert resp.status_code == 200
    names = [s["id"] for s in resp.json()["data"][:3]]
    assert names[0] == "kee-knowledge-similarity-analyzer"
