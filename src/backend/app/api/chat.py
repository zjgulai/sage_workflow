from __future__ import annotations

from functools import lru_cache
from typing import Literal

from fastapi import APIRouter, Depends, Query

from app.core.config import get_settings
from app.services.contextual_routing import ContextualRoutingService
from app.services.routing import RoutingService
from app.services.skill_index import SkillIndexService

router = APIRouter(prefix="/api/chat", tags=["Chat"])


@lru_cache(maxsize=1)
def get_contextual_routing_service() -> ContextualRoutingService:
    return ContextualRoutingService(get_settings())


CONTEXT_SKILL_CATEGORIES = {
    "cbec-customer-voice-analyzer": "跨平台客户之声",
    "da-voc-sentiment-analyzer": "批量评论分析",
    "voc-single-post-intelligence-mining": "VOC 单评论分析",
    "da-social-sentiment-tracker": "长期社媒舆情",
}


def skill_details(names: list[str]) -> list[dict[str, str]]:
    service = SkillIndexService(get_settings())
    details: list[dict[str, str]] = []
    for name in names[:6]:
        try:
            skill = service.get_skill(name)
            details.append(
                {
                    "name": name,
                    "quick_tip": skill.quick_tip if skill else "",
                    "business_domain": skill.business_domain if skill else "",
                }
            )
        except (OSError, ValueError):
            details.append({"name": name, "quick_tip": "", "business_domain": ""})
    return details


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
    query: str = Query(..., min_length=1, description="User's business request"),
    use_llm: bool = Query(False, description="Use LLM for routing"),
    workflow_context: Literal["general", "voc-comment-analysis"] = Query(
        "general",
        description="Explicit interaction context; general fails closed for content-only input",
    ),
    expert_id: str | None = Query(
        default=None,
        description="Optional Sanbao expert context for Expert-Scoped BM25 routing",
    ),
    context_service: ContextualRoutingService = Depends(
        get_contextual_routing_service
    ),
):
    """
    Analyze user intent and recommend matching workflow + skills.

    Applies explicit interaction context first. Only an explicit general-chat
    request may continue to LLM or keyword routing.
    Returns: {detected_category, confidence, recommended_workflow, suggested_skills, reasoning}
    """
    context_decision = context_service.decide(query, workflow_context)
    if context_decision.action == "clarify":
        question = context_decision.clarification_question or "请补充你的任务意图。"
        return {
            "success": True,
            "data": {
                "decision": "clarify",
                "needs_clarification": True,
                "clarification_question": question,
                "interaction_context": workflow_context,
                "expert_id": expert_id,
                "runtime_stage": context_decision.runtime_stage,
                "detected_category": "待确认意图",
                "confidence": 0.0,
                "recommended_workflow": None,
                "suggested_skills": [],
                "reasoning": question,
                "matched_keywords": list(context_decision.matched_signals),
                "source": "context_policy",
            },
        }
    if context_decision.action == "route" and context_decision.selected_skill:
        selected_skill = context_decision.selected_skill
        reasoning = (
            "已匹配明确的 VOC 子场景信号。"
            if context_decision.reason == "explicit_context_signal"
            else "已选择 VOC 评论分析模式，裸内容按单条评论分析处理。"
        )
        return {
            "success": True,
            "data": {
                "decision": "route",
                "needs_clarification": False,
                "clarification_question": None,
                "interaction_context": workflow_context,
                "expert_id": expert_id,
                "runtime_stage": context_decision.runtime_stage,
                "detected_category": CONTEXT_SKILL_CATEGORIES.get(
                    selected_skill, "VOC 评论分析"
                ),
                "confidence": 1.0,
                "recommended_workflow": None,
                "suggested_skills": skill_details([selected_skill]),
                "reasoning": reasoning,
                "matched_keywords": list(context_decision.matched_signals),
                "source": "context_policy",
            },
        }

    # Only explicit general-chat requests may reach LLM/keyword routing.
    if use_llm:
        from app.services.routing import route_intent_with_llm

        llm_result = route_intent_with_llm(query)
        if llm_result:
            details = skill_details(list(llm_result.get("skills", [])))

            return {
                "success": True,
                "data": {
                    "decision": "route",
                    "needs_clarification": False,
                    "clarification_question": None,
                    "interaction_context": workflow_context,
                "expert_id": expert_id,
                    "runtime_stage": "catalog",
                    "detected_category": llm_result.get("category", "通用"),
                    "confidence": llm_result.get("confidence", 0.8),
                    "recommended_workflow": llm_result.get("workflow_id"),
                    "suggested_skills": details or [
                        {"name": s, "quick_tip": "", "business_domain": ""}
                        for s in llm_result.get("skills", [])[:6]
                    ],
                    "reasoning": llm_result.get("reasoning", ""),
                    "matched_keywords": [],
                    "source": "llm",
                },
            }

    # Fall through to keyword + shared BM25 routing
    query_lower = query.lower()

    scored: list[tuple[int, dict]] = []
    for pattern in INTENT_PATTERNS:
        score = sum(1 for kw in pattern["keywords"] if kw.lower() in query_lower)
        scored.append((score, pattern))

    scored.sort(key=lambda x: -x[0])
    top = scored[0]

    idx_service = SkillIndexService(get_settings())
    bm25_ranked = idx_service._bm25_scorer.rank(
        query,
        top_k=6,
        expert_id=expert_id,
        expert_mode="filter" if expert_id else "prior",
    )

    if top[0] == 0 and not bm25_ranked:
        return {
            "success": True,
            "data": {
                "detected_category": "通用",
                "decision": "clarify",
                "needs_clarification": True,
                "clarification_question": "请补充你希望系统执行的动作和期望输出。",
                "interaction_context": workflow_context,
                "expert_id": expert_id,
                "runtime_stage": "catalog",
                "confidence": 0.0,
                "recommended_workflow": None,
                "suggested_skills": [],
                "reasoning": (
                    "未匹配到特定业务场景。请补充你希望系统执行的动作和期望输出，例如："
                    "'我想分析母婴品类在Amazon上的选品机会' 或 "
                    "'帮我优化广告投放的ROAS'。"
                ),
                "matched_keywords": [],
                "related_domains": [],
                "source": "keyword",
            },
        }

    rs = RoutingService(get_settings())
    if top[0] > 0:
        pattern = top[1]
        confidence = min(max(top[0] * 0.25, 0.55 if bm25_ranked else 0.25), 1.0)
        suggested_skills: list[str] = [n for n, _ in bm25_ranked[:4]]
        if pattern.get("workflow_id"):
            wf = rs.get_workflow(pattern["workflow_id"])
            if wf:
                for ws_skill in wf.get("skills", []):
                    if ws_skill not in suggested_skills:
                        suggested_skills.append(ws_skill)
        elif pattern.get("skill_hint") and pattern["skill_hint"] not in suggested_skills:
            suggested_skills.insert(0, pattern["skill_hint"])
        suggested_skills = suggested_skills[:6]
        details = skill_details(suggested_skills)
        matched_kw = [kw for kw in pattern["keywords"] if kw.lower() in query_lower]
        reasoning = (
            f"检测到关键词: {', '.join(matched_kw[:5])}，结合 BM25 词法评分匹配到 {pattern['category']} 场景。"
        )
        detected_category = pattern["category"]
        rec_wf = pattern.get("workflow_id")
    else:
        suggested_skills = [n for n, _ in bm25_ranked[:6]]
        details = skill_details(suggested_skills)
        lead_domain = details[0]["business_domain"] if details and details[0]["business_domain"] else "跨境电商"
        detected_category = lead_domain
        top_score = bm25_ranked[0][1]
        confidence = min(round(top_score / 12.0, 2), 0.95)
        rec_wf = None
        for wf in rs.get_workflows():
            if suggested_skills[0] in wf.get("skills", []):
                rec_wf = wf["id"]
                break
        matched_kw = [suggested_skills[0]]
        reasoning = f"基于 {len(idx_service.skills)} 技能 BM25+CJK 路由基准匹配 Top 候选：{', '.join(suggested_skills[:3])}。"

    return {
        "success": True,
        "data": {
            "decision": "route",
            "needs_clarification": False,
            "clarification_question": None,
            "interaction_context": workflow_context,
            "expert_id": expert_id,
            "runtime_stage": "catalog",
            "detected_category": detected_category,
            "confidence": round(confidence, 2),
            "recommended_workflow": rec_wf,
            "suggested_skills": details,
            "reasoning": reasoning,
            "matched_keywords": matched_kw[:8],
            "source": "keyword",
        },
    }
