#!/usr/bin/env python3
"""Phase-2 M2/M3: map xpert tids + unmapped lute skills to Sanbao experts.

M2 backbone: 96 s2 workflow names -> expert(s), hand-curated (workflow semantics
map cleanly onto the 50 AGT roles). Post/domain markers kept as documentation
only; s2 is the authoritative axis because every tid carries exactly one s2.

M3: lute skills without Sanbao name-bridge get an explicit per-skill mapping
(hand-curated from name + description; ~71 entries).

Output: scripts/taxonomy_mappings.json consumed by build_org_taxonomy.py.
"""
import json
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "src/backend/app/data/org_taxonomy.json"
OUT = ROOT / "scripts/taxonomy_mappings.json"

# ---- M2: s2 workflow -> expert ids (primary first) ----
S2_EXPERT_MAP = {
    "业务实验与因果评估工作流": ["AGT-035"],
    "交易反欺诈工作流": ["AGT-050", "AGT-044"],
    "交易异常处理工作流": ["AGT-040", "AGT-037"],
    "会员体系与权益工作流": ["AGT-034", "AGT-039"],
    "供应商准入工作流": ["AGT-014", "AGT-018"],
    "供应商寻源工作流": ["AGT-014", "AGT-007"],
    "供应商绩效与退出工作流": ["AGT-014", "AGT-018"],
    "促销与折扣管理工作流": ["AGT-026"],
    "公司战略与年度规划工作流": ["AGT-001", "AGT-003"],
    "关务与贸易合规工作流": ["AGT-019", "AGT-044"],
    "关键客户销售工作流": ["AGT-025", "AGT-036"],
    "内容选题与排期工作流": ["AGT-030"],
    "内部控制与审计工作流": ["AGT-005"],
    "单位经济性分析工作流": ["AGT-003", "AGT-041"],
    "即时配送调度监控工作流": ["AGT-020", "AGT-019"],
    "品牌定位与传播规划工作流": ["AGT-029"],
    "品类战略规划工作流": ["AGT-008", "AGT-007"],
    "商业内容审编发布工作流": ["AGT-030", "AGT-031"],
    "商业合同与争议工作流": ["AGT-043"],
    "商品上架发布工作流": ["AGT-022", "AGT-021"],
    "商品下架与召回协同工作流": ["AGT-020", "AGT-017"],
    "商品与内容治理工作流": ["AGT-045", "AGT-022"],
    "商品主数据维护工作流": ["AGT-045"],
    "商品内容与合规审核工作流": ["AGT-044", "AGT-022"],
    "商品可售率管理工作流": ["AGT-017", "AGT-020"],
    "商品安全事件与召回工作流": ["AGT-018", "AGT-044"],
    "商品本地化上市工作流": ["AGT-028"],
    "商品生命周期管理工作流": ["AGT-017"],
    "商品组合规划工作流": ["AGT-008", "AGT-026"],
    "商品质量标准工作流": ["AGT-018"],
    "商家入驻与开店工作流": ["AGT-024", "AGT-021"],
    "商家分层经营工作流": ["AGT-024", "AGT-021"],
    "商家清退工作流": ["AGT-024", "AGT-027"],
    "商家风险治理工作流": ["AGT-050", "AGT-044"],
    "国际履约工作流": ["AGT-019", "AGT-020"],
    "媒体关系工作流": ["AGT-029"],
    "客户体验洞察工作流": ["AGT-038"],
    "客户分层与画像工作流": ["AGT-034", "AGT-006"],
    "客户咨询处理工作流": ["AGT-036"],
    "客户投诉处理工作流": ["AGT-037"],
    "客户流失预警与召回工作流": ["AGT-034"],
    "客户生命周期运营工作流": ["AGT-034"],
    "客服知识与话术工作流": ["AGT-036", "AGT-039"],
    "履约网络规划工作流": ["AGT-020", "AGT-016"],
    "平台商家结算工作流": ["AGT-040"],
    "平台招商工作流": ["AGT-024", "AGT-025"],
    "平台活动运营工作流": ["AGT-026", "AGT-032"],
    "年度预算与滚动预测工作流": ["AGT-041"],
    "库存健康与清理工作流": ["AGT-017"],
    "库存分配与调拨工作流": ["AGT-017", "AGT-020"],
    "店铺经营计划工作流": ["AGT-021", "AGT-001"],
    "店铺页面运营工作流": ["AGT-022", "AGT-021"],
    "承运商管理工作流": ["AGT-019", "AGT-020"],
    "技术服务与事件响应工作流": ["AGT-047", "AGT-049"],
    "拉新与激活工作流": ["AGT-035", "AGT-032"],
    "指标体系与经营看板工作流": ["AGT-045", "AGT-003"],
    "推荐搜索算法运营工作流": ["AGT-024", "AGT-049"],
    "搜索与站内流量运营工作流": ["AGT-022", "AGT-032"],
    "支付对账与差错工作流": ["AGT-040"],
    "效果广告投放工作流": ["AGT-032"],
    "整合营销传播工作流": ["AGT-029", "AGT-030"],
    "智能补货工作流": ["AGT-016"],
    "本地供给运营工作流": ["AGT-024", "AGT-020"],
    "本地补贴与活动工作流": ["AGT-026", "AGT-035"],
    "消费者与数据合规工作流": ["AGT-044", "AGT-043"],
    "渠道战略与拓展工作流": ["AGT-024", "AGT-025"],
    "目标市场进入工作流": ["AGT-024"],
    "直播场控运营工作流": ["AGT-033", "AGT-030"],
    "直播策划与排品工作流": ["AGT-030", "AGT-033"],
    "组织与零售人力规划工作流": ["AGT-004"],
    "经营损益分析工作流": ["AGT-003", "AGT-041"],
    "经营目标与绩效复盘工作流": ["AGT-001", "AGT-003"],
    "经销商经营工作流": ["AGT-025"],
    "舆情与危机沟通工作流": ["AGT-029", "AGT-043"],
    "订单履约监控工作流": ["AGT-020"],
    "设施与作业安全治理工作流": ["AGT-050", "AGT-018"],
    "资本项目与投资者沟通工作流": ["AGT-041", "MGT-001"],
    "跨境价格与汇率工作流": ["AGT-026", "AGT-042"],
    "转化率优化工作流": ["AGT-023", "AGT-035"],
    "达人筛选与合作工作流": ["AGT-033"],
    "退换货与退款工作流": ["AGT-037", "AGT-020"],
    "退货逆向履约工作流": ["AGT-020"],
    "采购订单管理工作流": ["AGT-015"],
    "采购谈判与合同工作流": ["AGT-015", "AGT-043"],
    "销售与运营计划工作流": ["AGT-016", "AGT-025"],
    "销售订单与回款工作流": ["AGT-025", "AGT-040"],
    "门店促销执行工作流": ["AGT-026", "AGT-025"],
    "门店开业筹备工作流": ["AGT-025", "AGT-024"],
    "门店排班与工时工作流": ["AGT-004", "AGT-025"],
    "门店日常经营工作流": ["AGT-025", "AGT-021"],
    "零售产品需求与发布工作流": ["AGT-009", "AGT-006"],
    "零售定价管理工作流": ["AGT-026"],
    "零售损耗与防损工作流": ["AGT-017", "AGT-018"],
    "零售数据治理工作流": ["AGT-045", "AGT-046"],
    "零售税务管理工作流": ["AGT-042"],
    "需求预测工作流": ["AGT-016"],
}

# ---- M3: lute skill (no Sanbao bridge) -> expert ids ----
LUTE_SKILL_MAP = {
    # knowledge engineering / skill governance -> AGT-048 积知
    "kee-anchor-based-text-splitter": ["AGT-048"],
    "kee-knowledge-similarity-analyzer": ["AGT-048"],
    "kee-mece-knowledge-extractor": ["AGT-048"],
    "kee-semantic-bucketer": ["AGT-048"],
    "kee-semantic-density-analyzer": ["AGT-048"],
    "kee-semantic-document-chunker": ["AGT-048"],
    "kee-taxonomy-normalizer": ["AGT-048"],
    "com-knowledge-extractor": ["AGT-048", "AGT-006"],
    "lute-llm-tech-research": ["AGT-048"],
    "lute-skills-doctor": ["AGT-048"],
    "lute-skills-eval": ["AGT-048"],
    "lute-skills-opt": ["AGT-048"],
    "lute-skills-creator": ["AGT-048"],
    "lute-skills-manage": ["AGT-048"],
    # seo / so-* Amazon ops suite
    "seo-competitor-analyzer": ["AGT-007", "AGT-022"],
    "seo-content-optimizer": ["AGT-030", "AGT-022"],
    "seo-geo-optimizer": ["AGT-022", "AGT-032"],
    "seo-main-hub": ["AGT-022", "AGT-032"],
    "seo-multilingual": ["AGT-028", "AGT-030"],
    "seo-technical-audit": ["AGT-022", "AGT-027"],
    "so-amazon-competitor-monitor": ["AGT-007", "AGT-021"],
    "so-amazon-listing-optimizer": ["AGT-022"],
    "so-amazon-ppc-analyzer": ["AGT-032"],
    "so-ecommerce-price-monitor": ["AGT-026", "AGT-007"],
    "so-multi-platform-listing-generator": ["AGT-022", "AGT-024"],
    "voc-single-post-intelligence-mining": ["AGT-006", "AGT-038"],
    # market research / product selection
    "cbec-bestseller-pattern-analyzer": ["AGT-007", "AGT-022"],
    "cbec-category-sourcing-report": ["AGT-007", "AGT-008"],
    "cbec-market-insight-selector": ["AGT-007", "AGT-008"],
    "cbec-market-viability-auditor": ["AGT-008", "AGT-003"],
    "cbec-product-data-analyzer": ["AGT-003", "AGT-007"],
    "cbec-scenario-product-scout": ["AGT-006", "AGT-008"],
    "cbec-trend-timing-analyzer": ["AGT-007", "AGT-035"],
    "company-research": ["AGT-007"],
    "cross-border-product-selection": ["AGT-006", "AGT-008"],
    "pp-competitor-intelligence": ["AGT-007"],
    "pp-jtbd-analyzer": ["AGT-006"],
    "pp-product-research-matrix": ["AGT-006", "AGT-008"],
    "da-amazon-sorftime-research": ["AGT-007", "AGT-021"],
    # listing / channel ops
    "cbec-etsy-seo-optimizer": ["AGT-022", "AGT-032"],
    # brand / design
    "cbec-logo-designer": ["AGT-031", "AGT-029"],
    "bm-brand-voice-extractor": ["AGT-029", "AGT-030"],
    "bm-marketing-content-suite": ["AGT-030", "AGT-031"],
    "bm-viral-video-analyzer": ["AGT-031", "AGT-035"],
    # intelligence / data
    "cbec-intelligence-radar": ["AGT-046", "AGT-048"],
    "da-ecom-insights": ["AGT-003", "AGT-001"],
    "da-social-sentiment-tracker": ["AGT-038", "AGT-029"],
    "data-web-scrapy-designer": ["AGT-046", "AGT-047"],
    # ecom analytics suite -> 经营分析
    "ecom-csv-processor": ["AGT-046", "AGT-003"],
    "ecom-daily-report": ["AGT-003"],
    "ecom-main-hub": ["AGT-003", "AGT-001"],
    "ecom-monthly-review": ["AGT-003", "AGT-001"],
    "ecom-promo-analysis": ["AGT-026", "AGT-035"],
    "ecom-quarterly-strategy": ["AGT-001", "AGT-003"],
    # need remaining ecom-* entries verified against data below
    "ecom-platform-price-monitor": ["AGT-026", "AGT-007"],
    # marketing suite
    "mkt-cold-email": ["AGT-025", "AGT-030"],
    "mkt-competitor-alternatives": ["AGT-007", "AGT-029"],
    "mkt-copywriting": ["AGT-030"],
    "mkt-email-sequence": ["AGT-034", "AGT-030"],
    "mkt-launch-strategy": ["AGT-029", "AGT-035"],
    "mkt-main-hub": ["AGT-030", "AGT-032"],
    "mkt-paid-ads": ["AGT-032"],
    "mkt-social-content": ["AGT-030", "AGT-031"],
    # gtm
    "gtm-gtm-strategy-planner": ["AGT-029", "AGT-035"],
    "gtm-icp-profiler": ["AGT-006", "AGT-025"],
    "gtm-outreach-automation": ["AGT-025", "AGT-033"],
    # supply chain
    "scm-inventory-forecaster": ["AGT-016", "AGT-017"],
    "scm-logistics-optimizer": ["AGT-019", "AGT-020"],
    "scm-logistics-tracker": ["AGT-019", "AGT-020"],
    "scm-main-hub": ["AGT-016", "AGT-019"],
    "scm-supplier-evaluator": ["AGT-014", "AGT-018"],
}


def main():
    data = json.loads(DATA.read_text(encoding="utf-8"))

    # sanity: every s2 in data must be mapped
    s2s = {t["s2"] for t in data["tids"]}
    missing_s2 = s2s - set(S2_EXPERT_MAP)
    extra_s2 = set(S2_EXPERT_MAP) - s2s
    if missing_s2:
        print("WARN unmapped s2:", sorted(missing_s2))
    if extra_s2:
        print("WARN stale s2 entries:", sorted(extra_s2))

    tid_map = {}
    for t in data["tids"]:
        exps = S2_EXPERT_MAP.get(t["s2"])
        if exps:
            tid_map[t["tid"]] = exps

    # lute skills lacking sanbao-bridge experts
    skill_map = {}
    skill_unmapped = []
    for s in data["lute_skills"]:
        if s.get("experts"):
            continue
        exps = LUTE_SKILL_MAP.get(s["name"])
        if exps:
            skill_map[s["name"]] = exps
        else:
            skill_unmapped.append(s["name"])

    out = {
        "meta": {
            "generated_by": "scripts/build_expert_mappings.py",
            "method": "s2-workflow->expert (hand-curated) + per-skill overrides",
        },
        "tid_experts": tid_map,
        "lute_skill_experts": skill_map,
    }
    OUT.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"tids mapped: {len(tid_map)}/{len(data['tids'])}")
    target = sum(1 for s in data["lute_skills"] if not s.get("experts"))
    print(f"lute skills mapped: {len(skill_map)}/{target}")
    if skill_unmapped:
        print("unmapped skills:", skill_unmapped)
    cnt = Counter(e for v in tid_map.values() for e in v)
    print("\nexpert coverage (tid mentions):")
    for eid, c in cnt.most_common():
        print(f"  {eid}: {c}")
    scnt = Counter(e for v in skill_map.values() for e in v)
    print("\nskill mentions:")
    for eid, c in scnt.most_common():
        print(f"  {eid}: {c}")


if __name__ == "__main__":
    main()
