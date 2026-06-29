"use client";

const BUSINESS_DOMAINS = [
  "跨境电商", "知识工程", "Skill管理", "数据分析", "数据洞察", "开发工具", "文档处理",
];

const TECH_TYPES = [
  "Orchestrator", "Analyzer", "Marketing", "DataAnalytics", "MarketResearch", "ProductPlanning",
];

const TECH_TYPE_LABELS_SHORT: Record<string, string> = {
  Orchestrator: "编排器", Analyzer: "分析器", Marketing: "营销",
  DataAnalytics: "数据分析", MarketResearch: "市场研究", ProductPlanning: "产品企划",
};

// Mock coverage data: darker blue = more skills
const COVERAGE: Record<string, Record<string, number>> = {
  "跨境电商":   { Orchestrator: 2, Analyzer: 6, Marketing: 5, DataAnalytics: 4, MarketResearch: 6, ProductPlanning: 3 },
  "知识工程":   { Orchestrator: 1, Analyzer: 4, Marketing: 0, DataAnalytics: 1, MarketResearch: 0, ProductPlanning: 1 },
  "Skill管理":  { Orchestrator: 2, Analyzer: 0, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
  "数据分析":   { Orchestrator: 0, Analyzer: 3, Marketing: 2, DataAnalytics: 3, MarketResearch: 2, ProductPlanning: 1 },
  "数据洞察":   { Orchestrator: 0, Analyzer: 2, Marketing: 1, DataAnalytics: 1, MarketResearch: 2, ProductPlanning: 0 },
  "开发工具":   { Orchestrator: 0, Analyzer: 0, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
  "文档处理":   { Orchestrator: 0, Analyzer: 1, Marketing: 0, DataAnalytics: 0, MarketResearch: 0, ProductPlanning: 0 },
};

function coverageColor(count: number): string {
  if (count === 0) return "#F8FAFC";
  if (count === 1) return "#EFF6FF";
  if (count <= 2) return "#BFDBFE";
  if (count <= 3) return "#93C5FD";
  if (count <= 4) return "#60A5FA";
  if (count <= 5) return "#3B82F6";
  return "#1E40AF";
}

function coverageTextColor(count: number): string {
  return count >= 4 ? "#fff" : "var(--ink-2)";
}

export default function Roadmap() {
  return (
    <>
      <div className="page-header">
        <h1>星链路线图</h1>
        <p className="lead">让每一个业务问题上链解决 — 能力建设路线图</p>
      </div>

      {/* Phase 1 */}
      <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-1)" }}>
        <h3>Phase 1: 基础能力 ✅ (已完成)</h3>
        <div className="roadmap-items">
          <div className="roadmap-item"><span className="icon">✅</span> 81 个生产级 Skill 入库</div>
          <div className="roadmap-item"><span className="icon">✅</span> 全部 Skill 可执行脚本化 (249 文件, 46K+ 行)</div>
          <div className="roadmap-item"><span className="icon">✅</span> 5 大 Hub 编排器 + 48 条路由规则</div>
          <div className="roadmap-item"><span className="icon">✅</span> Universal Skill Schema v1.1.0 + 六维评估 + 自动优化</div>
          <div className="roadmap-item"><span className="icon">✅</span> 71 节点知识图谱 + Iron Law Testing 标准化</div>
        </div>
      </div>

      {/* Phase 2 */}
      <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-2)" }}>
        <h3>Phase 2: 产品化 🔨 (进行中)</h3>
        <div className="roadmap-items">
          <div className="roadmap-item">
            <span className="icon">🔨</span>
            <div>
              <strong>路特星链 Web 平台</strong>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 4 }}>
                <div style={{ flex: 1, maxWidth: 200, height: 6, background: "var(--bg)", borderRadius: 3, overflow: "hidden" }}>
                  <div style={{ width: "65%", height: "100%", background: "var(--phase-2)", borderRadius: 3 }} />
                </div>
                <span style={{ fontSize: 11, color: "var(--muted)" }}>65%</span>
              </div>
            </div>
          </div>
          <div className="roadmap-item">
            <span className="icon">🔨</span>
            <div>
              <strong>SkillRunner 执行引擎</strong>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 4 }}>
                <div style={{ flex: 1, maxWidth: 200, height: 6, background: "var(--bg)", borderRadius: 3, overflow: "hidden" }}>
                  <div style={{ width: "30%", height: "100%", background: "var(--phase-2)", borderRadius: 3 }} />
                </div>
                <span style={{ fontSize: 11, color: "var(--muted)" }}>30%</span>
              </div>
            </div>
          </div>
          <div className="roadmap-item"><span className="icon">📋</span> Workspace + WorkflowRun 数据持久化</div>
          <div className="roadmap-item"><span className="icon">📋</span> 链上对话 (意图路由 + Skill 推荐)</div>
        </div>
      </div>

      {/* Phase 3 */}
      <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-3)" }}>
        <h3>Phase 3: 生态化 📋 (规划中)</h3>
        <div className="roadmap-items">
          <div className="roadmap-item"><span className="icon">📋</span> 外部 API 适配器 (Amazon / Reddit / YouTube)</div>
          <div className="roadmap-item"><span className="icon">📋</span> 多租户 + 团队协作 + Skill 市场</div>
          <div className="roadmap-item"><span className="icon">📋</span> 自动触发 (定时巡检 + 异常自动执行)</div>
          <div className="roadmap-item"><span className="icon">📋</span> 第三方 Skill 集成 SDK</div>
          <div className="roadmap-item"><span className="icon">📋</span> 跨组织路由与联邦学习</div>
        </div>
      </div>

      {/* Coverage Matrix */}
      <div className="detail-section" style={{ marginTop: 28 }}>
        <h3>能力覆盖矩阵</h3>
        <p style={{ fontSize: 13, color: "var(--muted)", marginBottom: 16 }}>
          业务域 × 技术类型 — 单元格颜色深浅表示该组合下的 Skill 数量
        </p>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12, minWidth: 600 }}>
            <thead>
              <tr>
                <th style={{ textAlign: "left", padding: "8px 12px", borderBottom: "2px solid var(--line)", color: "var(--muted)", fontWeight: 600 }}>
                  业务域 \ 技术类型
                </th>
                {TECH_TYPES.map(tt => (
                  <th
                    key={tt}
                    style={{
                      textAlign: "center", padding: "8px 6px", borderBottom: "2px solid var(--line)",
                      color: "var(--muted)", fontWeight: 600, fontSize: 11,
                    }}
                  >
                    {TECH_TYPE_LABELS_SHORT[tt]}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {BUSINESS_DOMAINS.map(domain => (
                <tr key={domain}>
                  <td style={{ padding: "8px 12px", borderBottom: "1px solid var(--line)", fontWeight: 600, whiteSpace: "nowrap" }}>
                    {domain}
                  </td>
                  {TECH_TYPES.map(tt => {
                    const count = COVERAGE[domain]?.[tt] ?? 0;
                    return (
                      <td
                        key={tt}
                        style={{
                          textAlign: "center", padding: "8px 6px", borderBottom: "1px solid var(--line)",
                          background: coverageColor(count),
                          color: coverageTextColor(count),
                          fontWeight: count > 0 ? 700 : 400,
                          fontSize: 13,
                          transition: "background .15s",
                        }}
                      >
                        {count || "-"}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ display: "flex", gap: 4, alignItems: "center", marginTop: 12, justifyContent: "flex-end" }}>
          <span style={{ fontSize: 11, color: "var(--muted)" }}>低</span>
          {[0, 1, 2, 3, 4, 5, 6].map(n => (
            <div
              key={n}
              style={{
                width: 20, height: 16, borderRadius: 2,
                background: coverageColor(n),
                border: "1px solid var(--line)",
              }}
            />
          ))}
          <span style={{ fontSize: 11, color: "var(--muted)", marginLeft: 4 }}>高</span>
        </div>
      </div>

      {/* Summary stats */}
      <div className="stats-row" style={{ marginTop: 28 }}>
        <div className="stat-card">
          <div className="val">81</div>
          <div className="label">总 Skills</div>
        </div>
        <div className="stat-card">
          <div className="val">7</div>
          <div className="label">业务域覆盖</div>
        </div>
        <div className="stat-card">
          <div className="val">18</div>
          <div className="label">技术类型</div>
        </div>
        <div className="stat-card">
          <div className="val">70%</div>
          <div className="label">覆盖率 (含≥1)</div>
        </div>
      </div>
    </>
  );
}
