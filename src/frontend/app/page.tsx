"use client";

import { getHealth, type HealthResponse } from "@/lib/api";
import { useEffect, useState } from "react";

type SignalAccent = "gold" | "cyan" | "green" | "red";

type SignalScenario = {
  id: string;
  label: string;
  metric: string;
  title: string;
  problem: string;
  workflow: string;
  route: string;
  graphPath: string[];
  evidence: string[];
  actions: string[];
  outcome: string;
  accent: SignalAccent;
};

const signalScenarios: SignalScenario[] = [
  {
    id: "ppc",
    label: "PPC 异常",
    metric: "ACOS +18%",
    title: "广告花费上升，但 Listing 转化没有跟上。",
    problem: "先判断是搜索词浪费、价格护栏失效，还是内容承诺与 VOC 不匹配。",
    workflow: "运营纠偏链",
    route: "DCE -> SAL -> SPA",
    graphPath: ["销售数据", "异常诊断", "Listing 修复", "PPC 动作队列"],
    evidence: ["订单 CSV", "搜索词报告", "近 14 天价格漂移", "差评 VOC 样本"],
    actions: ["生成否定词候选", "复核价格护栏", "重排 Listing 修复项"],
    outcome: "输出 KPI 复盘和可执行运营队列",
    accent: "green"
  },
  {
    id: "selection",
    label: "选品不确定",
    metric: "机会分 62",
    title: "类目看起来有空间，但 VOC 证据不足。",
    problem: "先把市场容量、竞品壁垒、用户任务和供应约束放进同一张决策卡。",
    workflow: "选品判断链",
    route: "DAS -> PRM -> PJA",
    graphPath: ["类目信号", "竞品拆解", "VOC 证据", "Go / Hold"],
    evidence: ["目标类目", "竞品 ASIN", "Review 样本", "成本与 MOQ"],
    actions: ["生成机会评分卡", "补齐风险账本", "给出 Go / Hold / No-Go"],
    outcome: "输出可汇报的选品判断依据",
    accent: "gold"
  },
  {
    id: "gtm",
    label: "上新节奏",
    metric: "首发 30 天",
    title: "产品准备上市，但目标用户、内容资产和触达节奏还散。",
    problem: "先确认 ICP、品牌语调、内容矩阵和渠道动作是否能支撑首发节奏。",
    workflow: "上市增长链",
    route: "GSP -> GIP -> BVE",
    graphPath: ["产品假设", "ICP 画像", "品牌语调", "GTM 路线图"],
    evidence: ["产品定位", "目标受众", "竞品内容", "渠道列表"],
    actions: ["生成 ICP 卡", "定义品牌语调", "拆分首发内容包"],
    outcome: "输出 GTM 路线图和内容执行包",
    accent: "cyan"
  },
  {
    id: "supply",
    label: "断货暴露",
    metric: "21 天窗口",
    title: "销量曲线和交期偏移正在挤压补货窗口。",
    problem: "先把销量预测、供应商交期、安全库存和物流风险连成一条控制链。",
    workflow: "供应链控制链",
    route: "DCE -> SIF -> SLO",
    graphPath: ["销量信号", "补货点", "供应商约束", "物流风险"],
    evidence: ["近 30 天销量", "FBA 库存", "供应商交期", "在途物流状态"],
    actions: ["计算补货点", "标记断货风险", "生成供应商追踪清单"],
    outcome: "输出安全库存带和补货行动",
    accent: "red"
  }
];

const valuePillars = [
  ["UX GATE 01", "先选择业务信号", "用户先选择业务信号，而不是被动阅读静态介绍。"],
  ["UX GATE 02", "解释推荐理由", "每次推荐都说明路径、证据缺口、下一步动作和汇报产出。"],
  ["UX GATE 03", "显示图谱路径", "信号、Skill、规则和产出在同一张路径上，不再是孤立卡片。"],
  ["UX GATE 04", "沉淀汇报闭环", "阶段性汇报从问题、依据、决策到行动形成可复用模板。"]
] as const;

const reportStack = [
  "项目识别",
  "用户场景",
  "问题机会",
  "功能架构",
  "价值评分",
  "路线图",
  "PPT 大纲",
  "视频脚本"
] as const;

export default function Home() {
  const [selectedSignalId, setSelectedSignalId] = useState(signalScenarios[0].id);
  const [health, setHealth] = useState<HealthResponse | null>(null);
  const selectedSignal =
    signalScenarios.find((signal) => signal.id === selectedSignalId) ?? signalScenarios[0];
  const sourceStats = health
    ? [
        `${health.skills_count} 个 Skill`,
        `${health.graph_code_entries} 个图谱编码`,
        `${health.routing_rules_count} 条路由规则`
      ]
    : ["读取中", "读取中", "读取中"];

  useEffect(() => {
    let active = true;

    getHealth()
      .then((healthData) => {
        if (active) {
          setHealth(healthData);
        }
      })
      .catch(() => {
        if (active) {
          setHealth(null);
        }
      });

    return () => {
      active = false;
    };
  }, []);

  return (
    <main className="site-shell">
      <section className="hero-section cn-hero">
        <nav className="nav-bar" aria-label="主导航">
          <a className="brand-mark" href="#top" aria-label="Lute Starlink">
            <span className="brand-sigil">路</span>
            <span>
              <strong>Lute Starlink</strong>
              <small>跨境 Skill 知识图谱工作台</small>
            </span>
          </a>
          <div className="nav-links">
            <a href="#operator">业务信号</a>
            <a href="#graph">知识图谱</a>
            <a href="#report">阶段汇报</a>
            <a href="/app">进入驾驶舱</a>
          </div>
        </nav>

        <div className="hero-grid hero-grid-interactive" id="top">
          <div className="hero-copy cn-copy">
            <p className="eyebrow">跨境电商 x Skill 入库 x 知识图谱</p>
            <h1>不是展示页，是把业务异常推入工作流的操作台。</h1>
            <p className="hero-lede">
              选择一个真实业务信号，系统同步给出推荐工作流、图谱路径、证据缺口和下一步动作。
              页面必须帮助运营、产品和管理层更快决策，而不是堆放漂亮但无用的卡片。
            </p>
            <div className="hero-actions">
              <a className="primary-cta" href="/app/workflows">
                进入路由编排
              </a>
              <a className="secondary-cta" href="/app/skills">
                检索 Skill 资产
              </a>
            </div>
            <div className="source-strip" aria-label="当前事实源">
              <span>事实源</span>
              {sourceStats.map((item, index) => (
                <strong key={`${item}-${index}`}>{item}</strong>
              ))}
            </div>
          </div>

          <section className="operator-panel" id="operator" aria-label="业务信号操作台">
            <div className="operator-panel-head">
              <span>实时路由模拟</span>
              <strong>{selectedSignal.workflow}</strong>
              <small>{selectedSignal.route}</small>
            </div>
            <div className="signal-switcher" role="list" aria-label="选择业务信号">
              {signalScenarios.map((signal) => (
                <button
                  aria-pressed={signal.id === selectedSignal.id}
                  className={`signal-button accent-${signal.accent}${signal.id === selectedSignal.id ? " is-active" : ""}`}
                  key={signal.id}
                  onClick={() => setSelectedSignalId(signal.id)}
                  type="button"
                >
                  <span>{signal.label}</span>
                  <strong>{signal.metric}</strong>
                </button>
              ))}
            </div>
            <article className={`route-verdict accent-${selectedSignal.accent}`} aria-live="polite">
              <p className="eyebrow">当前判断</p>
              <span className="route-pill">推荐工作流：{selectedSignal.workflow}</span>
              <h2>{selectedSignal.title}</h2>
              <p>{selectedSignal.problem}</p>
              <strong>{selectedSignal.outcome}</strong>
            </article>
          </section>
        </div>
      </section>

      <section className="graph-section interactive-graph-section" id="graph" aria-labelledby="graph-title">
        <div className="graph-copy">
          <p className="eyebrow">知识图谱表达层</p>
          <h2 id="graph-title">用户每点一次信号，就看到一条可解释路径。</h2>
          <p>
            系统把 skills/、layout/skills_structure.csv、skills_master_index.yaml 和路由规则组合成可解释图谱。
            图谱不是装饰，它必须回答“为什么走这条工作流、缺什么证据、下一步做什么”。
          </p>
        </div>

        <div className={`decision-map accent-${selectedSignal.accent}`} aria-label="动态知识图谱路径">
          <div className="decision-map-head">
            <span>{selectedSignal.label}</span>
            <strong>{selectedSignal.workflow}</strong>
            <small>{selectedSignal.route}</small>
          </div>
          <div className="decision-path">
            {selectedSignal.graphPath.map((node, index) => (
              <article className="decision-node" key={node}>
                <span>{String(index + 1).padStart(2, "0")}</span>
                <strong>{node}</strong>
              </article>
            ))}
          </div>
          <div className="decision-ledgers">
            <section>
              <h3>必须补齐的证据</h3>
              <ul>
                {selectedSignal.evidence.map((item) => (
                  <li key={item}>{item}</li>
                ))}
              </ul>
            </section>
            <section>
              <h3>下一步动作</h3>
              <ul>
                {selectedSignal.actions.map((item) => (
                  <li key={item}>{item}</li>
                ))}
              </ul>
            </section>
          </div>
        </div>
      </section>

      <section className="workflow-section" aria-labelledby="workflow-title">
        <div className="section-heading">
          <p className="eyebrow">交互不是动画，是决策反馈</p>
          <h2 id="workflow-title">页面必须把用户从“看见信息”推进到“知道下一步”。</h2>
        </div>
        <div className="workflow-grid">
          {valuePillars.map(([tag, title, body]) => (
            <article className="workflow-card accent-gold" key={title}>
              <p>{tag}</p>
              <h3>{title}</h3>
              <span>{body}</span>
            </article>
          ))}
        </div>
      </section>

      <section className="report-section" id="report" aria-labelledby="report-title">
        <div className="section-heading">
          <p className="eyebrow">阶段性汇报专用</p>
          <h2 id="report-title">从项目识别到视频脚本，形成一条复用工作流。</h2>
        </div>
        <div className="report-rail">
          {reportStack.map((item, index) => (
            <article className="report-step" key={item}>
              <span>{String(index + 1).padStart(2, "0")}</span>
              <strong>{item}</strong>
            </article>
          ))}
        </div>
      </section>
    </main>
  );
}
