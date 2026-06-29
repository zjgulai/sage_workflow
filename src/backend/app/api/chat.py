from __future__ import annotations

from fastapi import APIRouter, Query

from app.core.config import get_settings
from app.services.routing import RoutingService
from app.services.skill_index import SkillIndexService

router = APIRouter(prefix="/api/chat", tags=["Chat"])

# Intent patterns: keyword -> workflow mapping
INTENT_PATTERNS = [
    # Product Selection
    {
        "keywords": [
            "选品", "新品", "市场机会", "品类分析", "选品方向",
            "什么产品", "哪个品类", "product selection", "ASIN",
            "sorftime", "jungle scout", "helium",
        ],
        "workflow_id": "product-selection",
        "category": "选品决策",
    },
    # GTM / Launch
    {
        "keywords": [
            "上市", "发布", "launch", "GTM", "go to market",
            "cold start", "冷启动", "推广", "品牌策略",
            "客户画像", "ICP", "品牌语调",
        ],
        "workflow_id": "gtm-launch",
        "category": "上市增长",
    },
    # Operations
    {
        "keywords": [
            "运营", "广告", "PPC", "ACoS", "ROAS",
            "listing优化", "转化率", "CVR", "竞品监控",
            "价格", "复盘", "KPI", "日报", "月报",
        ],
        "workflow_id": "operations-optimization",
        "category": "运营优化",
    },
    # Supply Chain
    {
        "keywords": [
            "供应链", "库存", "补货", "物流", "供应商",
            "1688", "FBA", "仓储", "备货", "头程",
            "安全库存", "EOQ",
        ],
        "workflow_id": "supply-chain",
        "category": "供应链控制",
    },
    # Knowledge Engineering
    {
        "keywords": [
            "知识", "文档", "分块", "语义", "提取",
            "MECE", "标准化", "标签", "chunk", "knowledge",
        ],
        "workflow_id": None,
        "category": "知识工程",
        "skill_hint": "kee-semantic-document-chunker",
    },
    # Skill Creation
    {
        "keywords": [
            "创建skill", "skill模板", "评估skill", "优化skill",
            "iron law", "skill质量",
        ],
        "workflow_id": None,
        "category": "Skill工程",
        "skill_hint": "lute-skills-creator",
    },
]


@router.get("/route-intent")
def route_intent(
    query: str = Query(..., description="User's business request"),
    use_llm: bool = Query(False, description="Use LLM for routing"),
):
    """
    Analyze user intent and recommend matching workflow + skills.

    Tries LLM-based routing first when use_llm=True, falls back to keyword matching.
    Returns: {detected_category, confidence, recommended_workflow, suggested_skills, reasoning}
    """
    # Try LLM first if requested
    if use_llm:
        from app.services.routing import route_intent_with_llm

        llm_result = route_intent_with_llm(query)
        if llm_result:
            # Enrich with skill details
            si = SkillIndexService(get_settings())
            skill_details = []
            for sname in llm_result.get("skills", [])[:6]:
                try:
                    s = si.get_skill(sname)
                    if s:
                        skill_details.append({
                            "name": sname,
                            "quick_tip": s.quick_tip,
                            "business_domain": s.business_domain,
                        })
                    else:
                        skill_details.append({
                            "name": sname,
                            "quick_tip": "",
                            "business_domain": "",
                        })
                except Exception:
                    skill_details.append({"name": sname, "quick_tip": "", "business_domain": ""})

            return {
                "success": True,
                "data": {
                    "detected_category": llm_result.get("category", "通用"),
                    "confidence": llm_result.get("confidence", 0.8),
                    "recommended_workflow": llm_result.get("workflow_id"),
                    "suggested_skills": skill_details or [
                        {"name": s, "quick_tip": "", "business_domain": ""}
                        for s in llm_result.get("skills", [])[:6]
                    ],
                    "reasoning": llm_result.get("reasoning", ""),
                    "matched_keywords": [],
                    "source": "llm",
                },
            }

    # Fall through to keyword matching (existing logic)
    query_lower = query.lower()

    # Score each pattern
    scored: list[tuple[int, dict]] = []
    for pattern in INTENT_PATTERNS:
        score = sum(1 for kw in pattern["keywords"] if kw.lower() in query_lower)
        scored.append((score, pattern))

    scored.sort(key=lambda x: -x[0])
    top = scored[0]

    if top[0] == 0:
        return {
            "success": True,
            "data": {
                "detected_category": "通用",
                "confidence": 0.0,
                "recommended_workflow": None,
                "suggested_skills": [],
                "reasoning": (
                    "未匹配到特定业务场景。请提供更多细节，例如："
                    "'我想分析母婴品类在Amazon上的选品机会' 或 "
                    "'帮我优化广告投放的ROAS'。"
                ),
                "related_domains": [],
                "source": "keyword",
            },
        }

    pattern = top[1]
    confidence = min(top[0] * 0.25, 1.0)

    # Get related skills
    rs = RoutingService(get_settings())
    suggested_skills: list[str] = []
    if pattern.get("workflow_id"):
        wf = rs.get_workflow(pattern["workflow_id"])
        if wf:
            suggested_skills = wf.get("skills", [])[:6]
    elif pattern.get("skill_hint"):
        suggested_skills = [pattern["skill_hint"]]

    # Attach detail for each suggested skill
    si = SkillIndexService(get_settings())
    skill_details = []
    for sname in suggested_skills:
        try:
            s = si.get_skill(sname)
            if s:
                skill_details.append({
                    "name": sname,
                    "quick_tip": s.quick_tip,
                    "business_domain": s.business_domain,
                })
            else:
                skill_details.append({
                    "name": sname,
                    "quick_tip": "",
                    "business_domain": "",
                })
        except Exception:
            skill_details.append({"name": sname, "quick_tip": "", "business_domain": ""})

    # Build reasoning
    matched_kw = [kw for kw in pattern["keywords"] if kw.lower() in query_lower]
    reasoning = (
        f"检测到关键词: {', '.join(matched_kw[:5])}，匹配到 {pattern['category']} 场景。"
    )

    return {
        "success": True,
        "data": {
            "detected_category": pattern["category"],
            "confidence": round(confidence, 2),
            "recommended_workflow": pattern.get("workflow_id"),
            "suggested_skills": skill_details,
            "reasoning": reasoning,
            "matched_keywords": matched_kw[:8],
            "source": "keyword",
        },
    }
