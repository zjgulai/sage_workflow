import type { WorkflowTemplate } from "@/lib/api";

type WorkflowDisplay = {
  name: string;
  domain: string;
  businessGoal: string;
  outputs: string[];
};

const workflowDisplays: Record<string, WorkflowDisplay> = {
  product_selection: {
    name: "选品判断链",
    domain: "产品企划",
    businessGoal: "在投入开发和备货前，验证 SKU 机会、需求质量和进入风险。",
    outputs: ["机会评分卡", "风险账本", "Go / Hold / No-Go 结论"]
  },
  go_to_market: {
    name: "上市增长链",
    domain: "GTM 增长",
    businessGoal: "把已验证产品假设转成 ICP、品牌语调、渠道资产和触达节奏。",
    outputs: ["GTM 路线图", "ICP 画像卡", "内容资产包", "外联任务队列"]
  },
  operations_optimization: {
    name: "运营纠偏链",
    domain: "销售运营",
    businessGoal: "把销售、广告、价格和评价漂移转成 Listing 与 PPC 行动。",
    outputs: ["KPI 复盘", "Listing 修复项", "PPC 浪费削减", "价格风险预警"]
  },
  supply_chain_control: {
    name: "供应链控制链",
    domain: "供应链控制",
    businessGoal: "连接需求信号、库存带宽、供应商约束和物流异常，降低断货与毛利风险。",
    outputs: ["补货点", "安全库存带", "供应商风险评级", "物流异常队列"]
  }
};

const phraseMap: Record<string, string> = {
  "category or product thesis": "品类或产品假设",
  "competitor ASIN list": "竞品 ASIN 列表",
  "Sorftime or marketplace export": "Sorftime 或平台导出数据",
  "VOC review sample": "VOC 评价样本",
  "product positioning": "产品定位",
  "target market": "目标市场",
  "budget envelope": "预算边界",
  "launch window": "上市窗口",
  "order CSV": "订单 CSV",
  "ad search term report": "广告搜索词报告",
  "listing snapshot": "Listing 快照",
  "historical sales": "历史销量",
  "lead-time data": "交期数据",
  "supplier profile": "供应商画像",
  "logistics tracking context": "物流追踪上下文",
  "opportunity scorecard": "机会评分卡",
  "risk ledger": "风险账本",
  "Go / Hold / No-Go verdict": "Go / Hold / No-Go 结论",
  "GTM roadmap": "GTM 路线图",
  "ICP card": "ICP 画像卡",
  "marketing content suite": "营销内容资产包",
  "outreach task queue": "外联任务队列",
  "KPI review": "KPI 复盘",
  "listing fixes": "Listing 修复项",
  "PPC waste cuts": "PPC 浪费削减",
  "price risk alerts": "价格风险预警",
  "reorder point": "补货点",
  "safety stock band": "安全库存带",
  "supplier risk rating": "供应商风险评级",
  "logistics exception queue": "物流异常队列"
};

const nodeMap: Record<string, string> = {
  "da-amazon-sorftime-research": "Amazon 市场数据",
  "cbec-market-insight-selector": "市场洞察选品判断",
  "pp-product-research-matrix": "产品研究矩阵",
  "pp-jtbd-analyzer": "JTBD 需求分析",
  "da-voc-sentiment-analyzer": "VOC 情绪证据",
  "gtm-gtm-strategy-planner": "GTM 策略规划",
  "gtm-icp-profiler": "ICP 用户画像",
  "bm-brand-voice-extractor": "品牌语调提炼",
  "bm-marketing-content-suite": "营销内容资产",
  "gtm-outreach-automation": "外联任务队列",
  "da-ecom-insights": "电商数据洞察",
  "so-amazon-listing-optimizer": "Listing 修复",
  "so-amazon-ppc-analyzer": "PPC 浪费分析",
  "so-amazon-competitor-monitor": "竞品动态监控",
  "ecom-platform-price-monitor": "平台价格护栏",
  "scm-inventory-forecaster": "库存预测",
  "scm-supplier-evaluator": "供应商风险评级",
  "scm-logistics-optimizer": "物流方案优化",
  "scm-logistics-tracker": "物流异常追踪"
};

export function getWorkflowDisplay(workflow: WorkflowTemplate): WorkflowDisplay {
  return workflowDisplays[workflow.id] ?? {
    name: workflow.name,
    domain: workflow.domain,
    businessGoal: workflow.business_goal,
    outputs: workflow.recommended_outputs.map(translatePhrase)
  };
}

export function translatePhrase(value: string): string {
  return phraseMap[value] ?? value;
}

export function translateSkillNode(value: string): string {
  return nodeMap[value] ?? value;
}

export function translateNextStep(step: string): string {
  if (step.startsWith("Collect required input: ")) {
    return `补齐输入：${translatePhrase(step.replace("Collect required input: ", ""))}`;
  }

  if (step.startsWith("Prepare output target: ")) {
    return `准备输出物：${translatePhrase(step.replace("Prepare output target: ", ""))}`;
  }

  if (step === "Review missing inputs before creating a workflow run.") {
    return "启动工作流前，先复核缺失输入和证据边界。";
  }

  if (step.startsWith("Clarify the business goal: ")) {
    return "补充业务目标：选品、上市、运营纠偏或供应链控制。";
  }

  if (step === "Provide at least one platform, dataset, risk signal, or target output.") {
    return "至少补充一个平台、数据集、风险信号或目标输出。";
  }

  if (step === "Choose one primary workflow family before routing.") {
    return "先选择一个主工作流方向，再进行路由。";
  }

  if (step === "Split mixed goals into separate workflow runs when both are important.") {
    return "如果多个目标都重要，拆成多个工作流分别处理。";
  }

  return step;
}

export function translateRouteReason(reason: string): string {
  if (reason.includes("did not match the current workflow keywords")) {
    return "当前描述没有命中可用工作流关键词，系统不会给出伪确定推荐。";
  }

  if (reason.includes("matched multiple workflow families")) {
    return "当前描述同时命中多个工作流方向，需要先确认主目标。";
  }

  if (reason.includes("Marketplace Operations Chain")) {
    return "意图命中运营纠偏链；路由从当前已入库 Skill 出发，并把外部执行保持在 MVP 范围之外。";
  }

  if (reason.includes("Product Selection Decision Chain")) {
    return "意图命中选品判断链；先验证机会、需求质量和进入风险，再决定是否投入。";
  }

  if (reason.includes("Launch Growth Chain")) {
    return "意图命中上市增长链；先把产品假设转成 ICP、内容资产和渠道节奏。";
  }

  if (reason.includes("Supply Chain Control Chain")) {
    return "意图命中供应链控制链；先连接需求、库存、供应商和物流约束。";
  }

  return reason;
}
