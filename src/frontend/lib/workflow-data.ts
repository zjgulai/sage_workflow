export type WorkflowAccent = "gold" | "cyan" | "green" | "red";

export type WorkflowPreview = {
  id: string;
  name: string;
  domain: string;
  businessGoal: string;
  requiredInputs: string[];
  nodes: string[];
  outputs: string[];
  accent: WorkflowAccent;
  keywords: string[];
};

export type SkillPreview = {
  name: string;
  domain: string;
  techType: string;
  complexity: "minimal" | "standard" | "complex";
  input: string;
  output: string;
  quickTip: string;
};

export type RouteRulePreview = {
  ruleId: string;
  from: string;
  to: string;
  condition: string;
  priority: number;
  threshold: number;
};

export const workflowPreviews: WorkflowPreview[] = [
  {
    id: "product_selection",
    name: "Product Selection Decision Chain",
    domain: "Product Planning",
    businessGoal: "Validate SKU opportunities before committing launch budget.",
    requiredInputs: [
      "category or product thesis",
      "competitor ASIN list",
      "Sorftime or marketplace export",
      "VOC review sample"
    ],
    nodes: [
      "da-amazon-sorftime-research",
      "cbec-market-insight-selector",
      "pp-product-research-matrix",
      "pp-jtbd-analyzer",
      "da-voc-sentiment-analyzer"
    ],
    outputs: ["opportunity scorecard", "risk ledger", "Go / Hold / No-Go verdict"],
    accent: "gold",
    keywords: ["product", "selection", "sku", "asin", "category", "选品", "新品", "类目"]
  },
  {
    id: "go_to_market",
    name: "Launch Growth Chain",
    domain: "GTM",
    businessGoal: "Turn a validated product thesis into a channel-ready launch plan.",
    requiredInputs: ["product positioning", "target market", "budget envelope", "launch window"],
    nodes: [
      "gtm-gtm-strategy-planner",
      "gtm-icp-profiler",
      "bm-brand-voice-extractor",
      "bm-marketing-content-suite",
      "gtm-outreach-automation"
    ],
    outputs: ["GTM roadmap", "ICP card", "marketing content suite", "outreach task queue"],
    accent: "cyan",
    keywords: ["gtm", "launch", "icp", "brand", "content", "上市", "营销", "内容", "品牌"]
  },
  {
    id: "operations_optimization",
    name: "Marketplace Operations Chain",
    domain: "Sales Operations",
    businessGoal: "Convert sales, ads, price, and review drift into listing and PPC actions.",
    requiredInputs: [
      "order CSV",
      "ad search term report",
      "listing snapshot",
      "competitor ASIN list"
    ],
    nodes: [
      "da-ecom-insights",
      "so-amazon-listing-optimizer",
      "so-amazon-ppc-analyzer",
      "so-amazon-competitor-monitor",
      "ecom-platform-price-monitor"
    ],
    outputs: ["KPI review", "listing fixes", "PPC waste cuts", "price risk alerts"],
    accent: "green",
    keywords: ["ops", "listing", "ppc", "acos", "price", "review", "运营", "广告", "价格"]
  },
  {
    id: "supply_chain_control",
    name: "Supply Chain Control Chain",
    domain: "Supply Chain",
    businessGoal: "Connect demand signals with supplier and logistics constraints.",
    requiredInputs: ["historical sales", "lead-time data", "supplier profile", "logistics context"],
    nodes: [
      "da-ecom-insights",
      "scm-inventory-forecaster",
      "scm-supplier-evaluator",
      "scm-logistics-optimizer",
      "scm-logistics-tracker"
    ],
    outputs: ["reorder point", "safety stock band", "supplier risk rating", "exception queue"],
    accent: "red",
    keywords: ["supply", "inventory", "supplier", "logistics", "stock", "供应链", "库存", "物流"]
  }
];

export const skillPreviews: SkillPreview[] = [
  {
    name: "da-amazon-sorftime-research",
    domain: "Market Intelligence",
    techType: "DataAnalysis",
    complexity: "complex",
    input: "Category, market, Sorftime export",
    output: "Demand and rank signal digest",
    quickTip: "Use before product matrix work when category timing is unclear."
  },
  {
    name: "cbec-market-insight-selector",
    domain: "Product Planning",
    techType: "ProductPlanning",
    complexity: "complex",
    input: "Market data, product thesis, channel constraints",
    output: "Opportunity direction and channel strategy verdict",
    quickTip: "Use as the main gate before product development spend."
  },
  {
    name: "pp-jtbd-analyzer",
    domain: "Product Planning",
    techType: "ProductPlanning",
    complexity: "complex",
    input: "VOC sample, competitor claims, user scenario",
    output: "JTBD map and buying trigger assumptions",
    quickTip: "Use after initial SKU scoring to validate demand quality."
  },
  {
    name: "gtm-gtm-strategy-planner",
    domain: "GTM",
    techType: "GTM",
    complexity: "complex",
    input: "Product verdict, market, budget, launch window",
    output: "Launch route and channel priority",
    quickTip: "Use when a product thesis is ready for market planning."
  },
  {
    name: "bm-brand-voice-extractor",
    domain: "Brand Marketing",
    techType: "BrandMarketing",
    complexity: "standard",
    input: "Brand samples, positioning, audience",
    output: "Voice guide and wording constraints",
    quickTip: "Use before generating content suites for consistency."
  },
  {
    name: "so-amazon-ppc-analyzer",
    domain: "Sales Operations",
    techType: "SalesOps",
    complexity: "standard",
    input: "Search term report, ACOS targets, campaign history",
    output: "Waste cuts and bid action queue",
    quickTip: "Use when ad spend is drifting faster than conversion."
  },
  {
    name: "ecom-platform-price-monitor",
    domain: "Sales Operations",
    techType: "SalesOps",
    complexity: "complex",
    input: "Platform price data and competitor baseline",
    output: "Price risk alert and margin guardrail",
    quickTip: "Use when price drift threatens contribution margin."
  },
  {
    name: "scm-inventory-forecaster",
    domain: "Supply Chain",
    techType: "SupplyChain",
    complexity: "standard",
    input: "Historical sales, lead time, stock levels",
    output: "Reorder point and safety stock band",
    quickTip: "Use before supplier negotiation or replenishment lock-in."
  }
];

export const routeRulePreviews: RouteRulePreview[] = [
  {
    ruleId: "CBEC_R001",
    from: "DAS",
    to: "PRM",
    condition: "user_intent == 'product_selection'",
    priority: 1,
    threshold: 0.7
  },
  {
    ruleId: "CBEC_R002",
    from: "PRM",
    to: "PJA",
    condition: "selection_confirmed == true",
    priority: 2,
    threshold: 0.75
  },
  {
    ruleId: "CBEC_R006",
    from: "PRM",
    to: "GSP",
    condition: "user_intent == 'go_to_market'",
    priority: 1,
    threshold: 0.75
  },
  {
    ruleId: "CBEC_R012",
    from: "DCE",
    to: "SPA",
    condition: "acos_optimization_needed",
    priority: 2,
    threshold: 0.6
  },
  {
    ruleId: "CBEC_R016",
    from: "DCE",
    to: "SIF",
    condition: "historical_sales_available",
    priority: 1,
    threshold: 0.8
  }
];

export function routeIntentPreview(intent: string): WorkflowPreview {
  const normalized = intent.toLowerCase();
  const scores = workflowPreviews.map((workflow) => ({
    workflow,
    score: workflow.keywords.filter((keyword) => normalized.includes(keyword.toLowerCase())).length
  }));
  scores.sort((a, b) => b.score - a.score);
  return scores[0]?.score ? scores[0].workflow : workflowPreviews[0];
}
