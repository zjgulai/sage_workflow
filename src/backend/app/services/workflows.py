from __future__ import annotations

from app.schemas.skill import RouteIntentResponse, WorkflowTemplate
from app.services.skill_index import SkillIndexService


WORKFLOW_TEMPLATES = [
    WorkflowTemplate(
        id="product_selection",
        name="Product Selection Decision Chain",
        domain="Product Planning",
        business_goal="Validate SKU opportunities before committing launch budget.",
        required_inputs=[
            "category or product thesis",
            "competitor ASIN list",
            "Sorftime or marketplace export",
            "VOC review sample",
        ],
        nodes=[
            "da-amazon-sorftime-research",
            "cross-border-product-selection",
            "pp-product-research-matrix",
            "pp-jtbd-analyzer",
            "da-voc-sentiment-analyzer",
        ],
        recommended_outputs=[
            "opportunity scorecard",
            "risk ledger",
            "Go / Hold / No-Go verdict",
        ],
    ),
    WorkflowTemplate(
        id="go_to_market",
        name="Launch Growth Chain",
        domain="GTM",
        business_goal="Turn a validated product thesis into a channel-ready launch plan.",
        required_inputs=[
            "product positioning",
            "target market",
            "budget envelope",
            "launch window",
        ],
        nodes=[
            "gtm-gtm-strategy-planner",
            "gtm-icp-profiler",
            "bm-brand-voice-extractor",
            "bm-marketing-content-suite",
            "gtm-outreach-automation",
        ],
        recommended_outputs=[
            "GTM roadmap",
            "ICP card",
            "marketing content suite",
            "outreach task queue",
        ],
    ),
    WorkflowTemplate(
        id="operations_optimization",
        name="Marketplace Operations Chain",
        domain="Sales Operations",
        business_goal="Convert sales, ads, price, and review drift into listing and PPC actions.",
        required_inputs=[
            "order CSV",
            "ad search term report",
            "listing snapshot",
            "competitor ASIN list",
        ],
        nodes=[
            "da-ecom-insights",
            "so-amazon-listing-optimizer",
            "so-amazon-ppc-analyzer",
            "so-amazon-competitor-monitor",
            "ecom-platform-price-monitor",
        ],
        recommended_outputs=[
            "KPI review",
            "listing fixes",
            "PPC waste cuts",
            "price risk alerts",
        ],
    ),
    WorkflowTemplate(
        id="supply_chain_control",
        name="Supply Chain Control Chain",
        domain="Supply Chain",
        business_goal="Reduce stockout and margin risk by connecting demand signals with supplier constraints.",
        required_inputs=[
            "historical sales",
            "lead-time data",
            "supplier profile",
            "logistics tracking context",
        ],
        nodes=[
            "da-ecom-insights",
            "scm-inventory-forecaster",
            "scm-supplier-evaluator",
            "scm-logistics-optimizer",
            "scm-logistics-tracker",
        ],
        recommended_outputs=[
            "reorder point",
            "safety stock band",
            "supplier risk rating",
            "logistics exception queue",
        ],
    ),
]

INTENT_KEYWORDS = {
    "product_selection": [
        "product",
        "selection",
        "sku",
        "asin",
        "sorftime",
        "category",
        "opportunity",
        "选品",
        "新品",
        "类目",
    ],
    "go_to_market": [
        "gtm",
        "launch",
        "icp",
        "brand",
        "content",
        "outreach",
        "上市",
        "营销",
        "内容",
        "品牌",
    ],
    "operations_optimization": [
        "ops",
        "operation",
        "listing",
        "ppc",
        "acos",
        "price",
        "review",
        "运营",
        "广告",
        "价格",
        "评价",
    ],
    "supply_chain_control": [
        "supply",
        "inventory",
        "supplier",
        "logistics",
        "stock",
        "lead time",
        "供应链",
        "库存",
        "物流",
        "供应商",
    ],
}


class WorkflowService:
    def __init__(self, skill_index: SkillIndexService) -> None:
        self._skill_index = skill_index

    def list_templates(self) -> list[WorkflowTemplate]:
        return WORKFLOW_TEMPLATES

    def route_intent(self, intent: str) -> RouteIntentResponse:
        workflow = self._match_workflow(intent)
        available_nodes = [
            node for node in workflow.nodes if self._skill_index.get_skill(node) is not None
        ]
        entry_skills = available_nodes[:2] if available_nodes else workflow.nodes[:2]

        return RouteIntentResponse(
            workflow_id=workflow.id,
            confidence=self._confidence(intent, workflow.id),
            reason=(
                f"Intent matched {workflow.name}; route starts from available repository "
                "skills and keeps external execution out of MVP scope."
            ),
            entry_skills=entry_skills,
            next_steps=[
                f"Collect required input: {workflow.required_inputs[0]}",
                f"Prepare output target: {workflow.recommended_outputs[0]}",
                "Review missing inputs before creating a workflow run.",
            ],
        )

    @staticmethod
    def _match_workflow(intent: str) -> WorkflowTemplate:
        normalized_intent = intent.casefold()
        scores = {
            workflow_id: sum(1 for keyword in keywords if keyword in normalized_intent)
            for workflow_id, keywords in INTENT_KEYWORDS.items()
        }
        selected_id = max(scores, key=lambda workflow_id: scores[workflow_id])
        if scores[selected_id] == 0:
            selected_id = "product_selection"
        return next(workflow for workflow in WORKFLOW_TEMPLATES if workflow.id == selected_id)

    @staticmethod
    def _confidence(intent: str, workflow_id: str) -> float:
        normalized_intent = intent.casefold()
        keywords = INTENT_KEYWORDS[workflow_id]
        matches = sum(1 for keyword in keywords if keyword in normalized_intent)
        return min(0.96, max(0.54, 0.56 + matches * 0.08))
