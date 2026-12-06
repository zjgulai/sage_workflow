"""Contract & boundary tests for Sanbao Market V1/V2 protocol and real diagnostics."""

from __future__ import annotations

import io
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
    assert payload["total"] == 81
    assert payload["source_url"] == "https://workflow.sagegogo.com/api/market/v1/skills.json"

    for item in payload["skills"]:
        assert SKILL_ID_RE.match(item["id"])
        assert not item["id"].endswith("-")
        assert item["displayName"]
        assert item["installable"] is True
        assert item["skillMdUrl"].startswith("https://workflow.sagegogo.com/api/market/v1/skills/")
        assert item["skillMdUrl"].endswith("/SKILL.md")
        assert item["compiled_md_chars"] <= MAX_COMPILED_MD_CHARS
        assert 1 <= item["bundle_file_count"] <= MAX_BUNDLE_FILES
        assert item["bundle_total_chars"] <= MAX_BUNDLE_TOTAL_CHARS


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
    assert body["total_skills"] == 81
    assert body["governance"]["sanbao_market_ready"] == 81
    assert body["governance"]["io_contract_complete"] == 81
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
    assert res.status == "failed"
    assert "TimeoutError" in res.error
