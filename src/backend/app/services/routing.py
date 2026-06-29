from __future__ import annotations

import yaml

from app.core.config import Settings
from app.schemas.models import RouteRule


ROUTE_GROUP_KEYS = ("cbec_routing", "ecommerce_routing", "ke_routing")

WORKFLOWS = [
    {
        "id": "product-selection",
        "name": "选品决策链",
        "description": "从品类探索到Go/No-Go裁决的完整决策链路",
        "domain": "CBEC",
        "icon": "Search",
        "color": "#059669",
        "entry_skill": "da-amazon-sorftime-research",
        "skills": [
            "da-amazon-sorftime-research",
            "cross-border-product-selection",
            "pp-product-research-matrix",
            "pp-jtbd-analyzer",
            "da-voc-sentiment-analyzer",
            "pp-competitor-intelligence",
        ],
        "route_rule_ids": ["CBEC_R001", "CBEC_R020", "CBEC_R002", "CBEC_R004", "CBEC_R005"],
    },
    {
        "id": "gtm-launch",
        "name": "上市增长链",
        "description": "从GTM策略到内容发布到外联的上市全流程",
        "domain": "CBEC",
        "icon": "Rocket",
        "color": "#B68A35",
        "entry_skill": "gtm-gtm-strategy-planner",
        "skills": [
            "gtm-gtm-strategy-planner",
            "gtm-icp-profiler",
            "bm-brand-voice-extractor",
            "bm-marketing-content-suite",
            "gtm-outreach-automation",
            "seo-geo-optimizer",
        ],
        "route_rule_ids": ["CBEC_R007", "CBEC_R008", "CBEC_R009", "CBEC_R010", "CBEC_R011"],
    },
    {
        "id": "operations-optimization",
        "name": "运营优化链",
        "description": "从销售复盘到Listing优化到PPC调整的日常运营闭环",
        "domain": "ECOMMERCE",
        "icon": "Zap",
        "color": "#0891B2",
        "entry_skill": "da-ecom-insights",
        "skills": [
            "da-ecom-insights",
            "so-amazon-listing-optimizer",
            "so-amazon-ppc-analyzer",
            "so-amazon-competitor-monitor",
            "so-ecommerce-price-monitor",
            "ecom-platform-price-monitor",
        ],
        "route_rule_ids": ["CBEC_R012", "CBEC_R013", "CBEC_R014", "CBEC_R015"],
    },
    {
        "id": "supply-chain",
        "name": "供应链控制链",
        "description": "从库存预测到供应商评估到物流优化的供应链闭环",
        "domain": "ECOMMERCE",
        "icon": "Package",
        "color": "#1E40AF",
        "entry_skill": "scm-inventory-forecaster",
        "skills": [
            "scm-inventory-forecaster",
            "scm-supplier-evaluator",
            "scm-logistics-optimizer",
            "scm-logistics-tracker",
            "da-ecom-insights",
        ],
        "route_rule_ids": ["CBEC_R016", "CBEC_R017", "CBEC_R018", "CBEC_R019"],
    },
]


# ── Code-to-name mapping built from master_index ──────────────────────────

def _build_code_to_name() -> dict[str, str]:
    """Map routing codes (e.g. DAS, SAL) to actual skill names."""
    mapping = {
        "DAS": "da-amazon-sorftime-research",
        "CPS": "cross-border-product-selection",
        "PRM": "pp-product-research-matrix",
        "PJA": "pp-jtbd-analyzer",
        "DVA": "da-voc-sentiment-analyzer",
        "PCI": "pp-competitor-intelligence",
        "SAL": "so-amazon-listing-optimizer",
        "SCM": "so-amazon-competitor-monitor",
        "SPA": "so-amazon-ppc-analyzer",
        "SEP": "so-ecommerce-price-monitor",
        "SMG": "so-multi-platform-listing-generator",
        "GSP": "gtm-gtm-strategy-planner",
        "GIP": "gtm-icp-profiler",
        "BVE": "bm-brand-voice-extractor",
        "BMC": "bm-marketing-content-suite",
        "GOA": "gtm-outreach-automation",
        "DCE": "da-ecom-insights",
        "SIF": "scm-inventory-forecaster",
        "SSE": "scm-supplier-evaluator",
        "SLO": "scm-logistics-optimizer",
        "SLT": "scm-logistics-tracker",
        "EMH": "ecom-main-hub",
        "ECP": "ecom-csv-processor",
        "EDR": "ecom-daily-report",
        "EMR": "ecom-monthly-review",
        "EQS": "ecom-quarterly-strategy",
        "EPA": "ecom-promo-analysis",
        "EPM": "ecom-platform-price-monitor",
        "MMH": "mkt-main-hub",
        "MAC": "mkt-ad-creative",
        "MPA": "mkt-paid-ads",
        "MCW": "mkt-copywriting",
        "MES": "mkt-email-sequence",
        "MCE": "mkt-cold-email",
        "MSC": "mkt-social-content",
        "MLS": "mkt-launch-strategy",
        "MCA": "mkt-competitor-alternatives",
        "MCO": "mkt-cro-optimization",
        "SMH": "scm-main-hub",
        "SIF_ECOM": "scm-inventory-forecaster",
        "SSE_ECOM": "scm-supplier-evaluator",
        "SEO": "seo-main-hub",
        "STA": "seo-technical-audit",
        "SCO": "seo-content-optimizer",
        "SCA": "seo-competitor-analyzer",
        "SML": "seo-multilingual",
        "SGO_ECOM": "seo-geo-optimizer",
        "BSG": "seo-geo-optimizer",
        "SGO": "seo-geo-optimizer",
        "LSM": "lute-skills-manage",
        "KE_SD_CHUNKER": "kee-semantic-document-chunker",
        "KE_SD_ANALYZER": "kee-semantic-density-analyzer",
        "KE_MECE_EXTRACTOR": "kee-mece-knowledge-extractor",
        "KE_TAXONOMY": "kee-taxonomy-normalizer",
        "KE_SEM_BUCKETER": "kee-semantic-bucketer",
        "KE_SIM_ANALYZER": "kee-knowledge-similarity-analyzer",
        "KE_ANCHOR_SPLITTER": "kee-anchor-based-text-splitter",
        "JSA": "cbec-jungle-scout-analyzer",
        "MIS": "cbec-market-insight-selector",
        "MVA": "cbec-market-viability-auditor",
        "APD": "cbec-ai-product-designer",
        "PAA": "cbec-product-attribute-analyzer",
        "ALE": "cbec-amazon-listing-expert",
        "BPA": "cbec-bestseller-pattern-analyzer",
        "TPG": "cbec-tech-pack-generator",
        "TTA": "cbec-trend-timing-analyzer",
        "SPS": "cbec-scenario-product-scout",
        "CVA": "cbec-customer-voice-analyzer",
        "SLO": "scm-logistics-optimizer",
    }
    return mapping


CODE_TO_NAME = _build_code_to_name()


def route_intent_with_llm(query: str) -> dict | None:
    """Use LLM to analyze user intent and recommend skills/workflows.

    Returns a dict with keys: category, workflow_id, reasoning, confidence, skills
    or None if LLM is unavailable.
    """
    try:
        import sys
        import os

        # Attempt to import the shared LLM pipeline from the skills directory
        skills_shared = os.path.join(
            os.path.dirname(os.path.dirname(os.path.dirname(__file__))),
            "skills",
            "_shared",
        )
        if skills_shared not in sys.path:
            sys.path.insert(0, skills_shared)

        # NOTE: LLMPipeline and PromptTemplate are expected to be importable
        # from the _shared directory of the skills/ tree. If they are not
        # available at runtime this function returns None, causing the caller
        # to fall through to keyword-based routing.
        from skills._shared.llm_pipeline import (  # type: ignore[import-untyped]
            LLMPipeline,
            PromptTemplate,
        )

        template = PromptTemplate(
            system="你是路特星链的AI助手。分析用户的业务需求，推荐最合适的Skill和工作流。",
            user="""用户需求: {query}

可用的工作流:
1. product-selection (选品决策链) - 品类分析、选品矩阵、JTBD验证、Go/No-Go裁决
2. gtm-launch (上市增长链) - GTM策略、ICP画像、品牌语调、内容生成、外联
3. operations-optimization (运营优化链) - 销售复盘、Listing优化、PPC审计、竞品监控
4. supply-chain (供应链控制链) - 库存预测、供应商评估、物流优化

请以JSON格式返回:
{{"category":"选品决策","workflow_id":"product-selection","reasoning":"...","confidence":0.85,"skills":["skill-name-1","skill-name-2"]}}

只返回JSON，不要其他内容。""",
            output_format="json",
            output_schema={
                "type": "object",
                "properties": {
                    "category": {"type": "string"},
                    "workflow_id": {"type": "string"},
                    "reasoning": {"type": "string"},
                    "confidence": {"type": "number"},
                    "skills": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["category", "reasoning", "confidence"],
            },
        )

        pipeline = LLMPipeline()
        if not pipeline.api_key:
            return None  # No API key, fall through to keyword matching

        messages = template.render(query=query)
        result = pipeline.run(messages, template=template)
        if result.success and result.parsed_json:
            return result.parsed_json
    except Exception:
        pass
    return None


class RoutingService:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings

    def load_routing_rules(self) -> dict:
        if not self._settings.routing_rules_path.exists():
            raise FileNotFoundError(
                f"Missing routing rules YAML: {self._settings.routing_rules_path}"
            )
        raw = yaml.safe_load(
            self._settings.routing_rules_path.read_text(encoding="utf-8")
        )
        return raw

    def get_workflows(self) -> list[dict]:
        return list(WORKFLOWS)

    def get_workflow(self, workflow_id: str) -> dict | None:
        for wf in WORKFLOWS:
            if wf["id"] == workflow_id:
                return wf
        return None

    def resolve_workflow_detail(self, workflow_id: str) -> dict | None:
        """Return a workflow with resolved nodes and edges from routing rules."""
        wf = self.get_workflow(workflow_id)
        if wf is None:
            return None

        raw = self.load_routing_rules()
        all_rules = {}
        for group_key in ROUTE_GROUP_KEYS:
            for item in raw.get(group_key, []):
                all_rules[item["rule_id"]] = item

        # Get matching rules and build nodes/edges
        edges = []
        seen_nodes = set()
        for rule_id in wf["route_rule_ids"]:
            item = all_rules.get(rule_id)
            if item is None:
                continue
            from_skill = CODE_TO_NAME.get(item.get("from", ""), item.get("from", ""))
            to_skill = CODE_TO_NAME.get(item.get("to", ""), item.get("to", ""))
            seen_nodes.add(from_skill)
            seen_nodes.add(to_skill)
            edges.append({
                "source": from_skill,
                "target": to_skill,
                "condition": item.get("condition", ""),
                "rule_id": rule_id,
            })

        nodes = [
            {
                "id": skill_name,
                "skill": skill_name,
                "description": "",
            }
            for skill_name in wf["skills"]
        ]

        result = {**wf, "nodes": nodes, "edges": edges}
        return result

    def get_routes_for_skill(self, name: str) -> list[RouteRule]:
        """Find all routing rules where this skill is 'from' or 'to'."""
        raw = self.load_routing_rules()
        rules = []

        # Find this skill's code(s) in the master index
        skill_codes = []
        for section_key in ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills"):
            section = raw.get(section_key, {}) if section_key in ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills") else {}
            # Actually, codes are in skills_master_index.yaml, not routing_rules.yaml
            # We'll use reverse mapping from CODE_TO_NAME
            for code, skill_name in CODE_TO_NAME.items():
                if skill_name == name:
                    skill_codes.append(code)
        skill_codes.append(name)  # also try the skill name itself

        # Flatten all rules
        for group_key in ROUTE_GROUP_KEYS:
            for item in raw.get(group_key, []):
                for code_or_name in skill_codes:
                    if item.get("from", "") == code_or_name or item.get("to", "") == code_or_name:
                        from_skill_name = CODE_TO_NAME.get(item.get("from", ""), item.get("from", ""))
                        to_skill_name = CODE_TO_NAME.get(item.get("to", ""), item.get("to", ""))
                        rules.append(RouteRule(
                            rule_id=str(item.get("rule_id", "")),
                            route_group=group_key,
                            from_code=str(item.get("from", "")),
                            from_skill=from_skill_name,
                            to_code=str(item.get("to", "")),
                            to_skill=to_skill_name,
                            condition=str(item.get("condition", "")),
                            threshold=float(item.get("threshold", 0.0)),
                            priority=int(item.get("priority", 0)),
                            fallback=str(item.get("fallback", "")),
                            conflict_codes=[str(c) for c in item.get("conflict_codes", [])],
                            description=str(item.get("description", "")),
                        ))
                        break  # one match per rule is enough
        return rules
