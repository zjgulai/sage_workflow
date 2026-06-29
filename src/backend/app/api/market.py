"""
Skill Market API — publish, browse, install third-party Skills.
"""
import os
import shutil
from pathlib import Path
import re

from fastapi import APIRouter, Depends, HTTPException, Query
from sqlalchemy.orm import Session
from app.core.database import get_db

router = APIRouter(prefix="/api/market", tags=["Market"])

MOCK_PUBLISHED_SKILLS = [
    {
        "id": "pub-001", "name": "wechat-social-miner", "version": "1.2.0",
        "author": "analytics-team", "description": "Mine WeChat social data for consumer insights",
        "domain": "数据分析", "downloads": 234, "rating": 4.5, "published_at": "2026-06-15",
    },
    {
        "id": "pub-002", "name": "tiktok-content-scheduler", "version": "2.0.1",
        "author": "content-ops", "description": "Schedule and optimize TikTok content calendar",
        "domain": "品牌营销", "downloads": 891, "rating": 4.8, "published_at": "2026-06-20",
    },
    {
        "id": "pub-003", "name": "cross-border-tax-calculator", "version": "1.0.0",
        "author": "finance-team", "description": "Calculate cross-border taxes and duties for e-commerce",
        "domain": "供应链", "downloads": 156, "rating": 4.2, "published_at": "2026-06-22",
    },
    {
        "id": "pub-004", "name": "aliexpress-trend-scanner", "version": "1.1.0",
        "author": "market-research", "description": "Scan AliExpress trending products by category",
        "domain": "选品决策", "downloads": 445, "rating": 4.6, "published_at": "2026-06-25",
    },
    {
        "id": "pub-005", "name": "email-a-b-tester", "version": "0.9.0",
        "author": "growth-hackers", "description": "A/B test email subject lines and content for conversion",
        "domain": "品牌营销", "downloads": 67, "rating": 3.9, "published_at": "2026-06-28",
    },
]

@router.get("/skills")
def list_market_skills(
    search: str = None, domain: str = None, sort: str = "downloads",
    page: int = 1, page_size: int = 20,
):
    """Browse published skills in the market."""
    skills = MOCK_PUBLISHED_SKILLS
    if domain:
        skills = [s for s in skills if s["domain"] == domain]
    if search:
        q = search.lower()
        skills = [s for s in skills if q in s["name"].lower() or q in s["description"].lower()]
    if sort == "downloads":
        skills = sorted(skills, key=lambda s: -s["downloads"])
    elif sort == "rating":
        skills = sorted(skills, key=lambda s: -s["rating"])
    elif sort == "newest":
        skills = sorted(skills, key=lambda s: s["published_at"], reverse=True)
    return {
        "success": True,
        "data": skills,
        "meta": {"total": len(skills), "page": 1, "page_size": page_size},
    }

@router.post("/install/{skill_id}")
def install_skill_real(skill_id: str):
    """Install a skill from the market into the local skills/ directory."""
    skill = next((s for s in MOCK_PUBLISHED_SKILLS if s["id"] == skill_id), None)
    if not skill:
        raise HTTPException(404, "Skill not found in market")

    # Validate skill name format (kebab-case, alphanumeric + hyphens only)
    if not re.match(r'^[a-z0-9]+(-[a-z0-9]+)*$', skill["name"]):
        raise HTTPException(400, f"Invalid skill name format: {skill['name']}")

    try:
        from app.core.config import get_settings
        skills_root = get_settings().repository_root / "skills"
    except Exception:
        skills_root = Path(__file__).resolve().parent.parent.parent.parent.parent / "skills"

    target_dir = (skills_root / skill["name"]).resolve()

    # Path traversal protection: ensure target is within skills/ directory
    if not str(target_dir).startswith(str(skills_root.resolve())):
        raise HTTPException(400, "Invalid skill path")

    if target_dir.exists():
        return {"success": True, "data": {"status": "already_installed", "name": skill["name"], "path": str(target_dir)}}

    # Create minimal skill structure
    target_dir.mkdir(parents=True, exist_ok=True)
    scripts_dir = target_dir / "scripts"
    scripts_dir.mkdir(exist_ok=True)

    # Write SKILL.md
    from datetime import datetime
    skill_md = f'''---
name: {skill["name"]}
description: |
  {skill["description"]}
  Installed from Skill Market by {skill["author"]}.
version: "{skill["version"]}"
complexity: "standard"
compatibility:
  claude: {{ status: "native" }}
  cursor: {{ status: "native" }}
  kimi: {{ status: "native" }}
---

# {skill["name"]}

{skill["description"]}

## Source
- Author: {skill["author"]}
- Market ID: {skill["id"]}
- Installed: {datetime.now().isoformat()}
'''
    skill_md_path = target_dir / "SKILL.md"
    skill_md_path.write_text(skill_md, encoding="utf-8")
    if skill_md_path.stat().st_size > 65536:  # 64KB limit
        import shutil
        shutil.rmtree(target_dir)
        raise HTTPException(400, "SKILL.md exceeds maximum size of 64KB")
    (scripts_dir / "__init__.py").touch()

    return {"success": True, "data": {"installed": skill["name"], "version": skill["version"], "path": str(target_dir), "message": f"Skill '{skill['name']}' installed to skills/ directory"}}

@router.post("/publish")
def publish_skill(
    name: str = Query(...), version: str = Query("1.0.0"),
    description: str = Query(""), author: str = Query(""),
):
    """Mock publish a new skill to the market."""
    return {"success": True, "data": {"name": name, "version": version, "status": "published", "message": f"Skill '{name}' v{version} published for review"}}
