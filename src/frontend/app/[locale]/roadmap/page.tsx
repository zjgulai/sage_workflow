"use client";

import { CheckCircle2, ClipboardList, Hammer } from "lucide-react";

const BUSINESS_DOMAINS = [
  "跨境电商",
  "知识工程",
  "Skill管理",
  "数据分析",
  "数据洞察",
  "开发工具",
  "文档处理",
];

const TECH_TYPES = [
  "Orchestrator",
  "Analyzer",
  "Marketing",
  "DataAnalytics",
  "MarketResearch",
  "ProductPlanning",
];

const TECH_TYPE_LABELS_SHORT: Record<string, string> = {
  Orchestrator: "编排器",
  Analyzer: "分析器",
  Marketing: "营销",
  DataAnalytics: "数据分析",
  MarketResearch: "市场研究",
  ProductPlanning: "产品企划",
};

const COVERAGE: Record<string, Record<string, number>> = {
  "跨境电商": { Orchestrator: 2, Analyzer: 6, Marketing: 5, DataAnalytics: 4, MarketResearch: 6, ProductPlanning: 3 },
  "知识工程": { Orchestrator: 1, Analyzer: 4, Marketing: 0, DataAnalytics: 1, MarketResearch: 0, ProductPlanning: 1 },
  "Skill管理": { Orchestrator: 2, Analyzer: 0, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
  "数据分析": { Orchestrator: 0, Analyzer: 3, Marketing: 2, DataAnalytics: 3, MarketResearch: 2, ProductPlanning: 1 },
  "数据洞察": { Orchestrator: 0, Analyzer: 2, Marketing: 1, DataAnalytics: 1, MarketResearch: 2, ProductPlanning: 0 },
  "开发工具": { Orchestrator: 0, Analyzer: 0, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
  "文档处理": { Orchestrator: 0, Analyzer: 1, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
};

function coverageColor(count: number): string {
  if (count === 0) return "#F4F7F5";
  if (count === 1) return "#E6F4EE";
  if (count <= 2) return "#C2E5D6";
  if (count <= 3) return "#86CCB0";
  if (count <= 4) return "#0D6E4F";
  if (count <= 5) return "#0A5C42";
  return "#084C36";
}

function coverageTextColor(count: number): string {
  return count >= 4 ? "#FFFFFF" : "#0B1914";
}

function RoadmapIcon({ type }: { type: "done" | "progress" | "planned" }) {
  if (type === "done") return <span className="roadmap-icon done"><CheckCircle2 size={14} /></span>;
  if (type === "progress") return <span className="roadmap-icon progress"><Hammer size={14} /></span>;
  return <span className="roadmap-icon planned"><ClipboardList size={14} /></span>;
}

export default function Roadmap() {
  return (
    <>
      <div className="page-header">
        <h1>星链路线图</h1>
        <p className="lead">从标准化 Skill 资产库、Fail-Closed 控制面到跨域自治生态的演进路径。</p>
        <p className="source-note">
          规划视图：阶段里程碑与能力覆盖热力矩阵反映产品建设规划。
        </p>
      </div>

      <div className="roadmap-board">
        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 01</span>
            <span className="tag phase-done">已完成</span>
          </div>
          <h2>标准化资产与控制面</h2>
          <div className="roadmap-items">
            <div className="roadmap-item"><RoadmapIcon type="done" /> 81 个生产级 Skill 统一入库</div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> 72 个标准脚本入口 (core.py / run.py)</div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> 5 大 Hub 编排器与归一化路由图谱</div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> Universal Skill Schema v1.1 与六维评估</div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> Fail-Closed Runtime Registry 编译门禁</div>
          </div>
        </section>

        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 02</span>
            <span className="tag phase-active">进行中</span>
          </div>
          <h2>全栈工作台与样本实证</h2>
          <div className="roadmap-items">
            <div className="roadmap-item">
              <RoadmapIcon type="progress" />
              <div className="roadmap-progress-block">
                <div className="roadmap-progress-label">
                  <strong>Sage Store Workflow Web 控制台</strong>
                  <span className="tabular-nums">85%</span>
                </div>
                <div className="roadmap-bar-track">
                  <div className="roadmap-bar-fill" style={{ width: "85%" }} />
                </div>
              </div>
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="progress" />
              <div className="roadmap-progress-block">
                <div className="roadmap-progress-label">
                  <strong>VOC 四样本契约与双臂评测</strong>
                  <span className="tabular-nums">45%</span>
                </div>
                <div className="roadmap-bar-track">
                  <div className="roadmap-bar-fill" style={{ width: "45%" }} />
                </div>
              </div>
            </div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> Workspace + WorkflowRun SQLite 持久化</div>
            <div className="roadmap-item"><RoadmapIcon type="done" /> 链上对话双层上下文策略路由</div>
          </div>
        </section>

        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 03</span>
            <span className="tag">规划中</span>
          </div>
          <h2>连接器授权与自治生态</h2>
          <div className="roadmap-items">
            <div className="roadmap-item"><RoadmapIcon type="planned" /> 生产级外部连接器 (Amazon / Reddit / YouTube)</div>
            <div className="roadmap-item"><RoadmapIcon type="planned" /> Runtime Dispatch 强策略拦截执行器</div>
            <div className="roadmap-item"><RoadmapIcon type="planned" /> 定时巡检与异常指标自动触发链路</div>
            <div className="roadmap-item"><RoadmapIcon type="planned" /> 第三方 Skill 签名审核与远程市场同步</div>
            <div className="roadmap-item"><RoadmapIcon type="planned" /> S6 业务归因闭环与回测基准库</div>
          </div>
        </section>
      </div>

      <section className="detail-section" style={{ marginTop: 24 }}>
        <div className="section-title-row">
          <h2>业务域 × 技术类型 能力覆盖热力矩阵</h2>
          <span className="tabular-nums">7 大业务域 · 核心算子密度分布</span>
        </div>
        <div className="data-table-wrap">
          <table className="heatmap-table">
            <thead>
              <tr>
                <th>业务域 \ 技术类型</th>
                {TECH_TYPES.map((tt) => (
                  <th key={tt} className="num-col">
                    {TECH_TYPE_LABELS_SHORT[tt]}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {BUSINESS_DOMAINS.map((domain) => (
                <tr key={domain}>
                  <td className="domain-cell">{domain}</td>
                  {TECH_TYPES.map((tt) => {
                    const count = COVERAGE[domain]?.[tt] ?? 0;
                    return (
                      <td
                        key={tt}
                        className="heat-cell tabular-nums"
                        style={{
                          background: coverageColor(count),
                          color: coverageTextColor(count),
                        }}
                      >
                        {count || "—"}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div className="heatmap-legend">
          <span>密度低</span>
          {[0, 1, 2, 3, 4, 5, 6].map((n) => (
            <span
              key={n}
              className="heatmap-swatch"
              style={{ background: coverageColor(n) }}
            />
          ))}
          <span>密度高</span>
        </div>
      </section>
    </>
  );
}
