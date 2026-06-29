"""
Skill Market API — publish, browse, install third-party Skills.
"""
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
def install_skill(skill_id: str):
    """Mock install a skill from the market."""
    skill = next((s for s in MOCK_PUBLISHED_SKILLS if s["id"] == skill_id), None)
    if not skill:
        raise HTTPException(404, "Skill not found in market")
    return {"success": True, "data": {"installed": skill["name"], "version": skill["version"], "message": f"Skill '{skill['name']}' installed successfully"}}

@router.post("/publish")
def publish_skill(
    name: str = Query(...), version: str = Query("1.0.0"),
    description: str = Query(""), author: str = Query(""),
):
    """Mock publish a new skill to the market."""
    return {"success": True, "data": {"name": name, "version": version, "status": "published", "message": f"Skill '{name}' v{version} published for review"}}
