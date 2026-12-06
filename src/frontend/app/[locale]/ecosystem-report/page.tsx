"use client";

import { useState, useEffect } from "react";
import { useLocale } from "next-intl";
import {
  AlertTriangle,
  BarChart3,
  ChevronDown,
  ClipboardList,
  Lightbulb,
  Package,
  PieChart as PieChartIcon,
  ShieldAlert,
  TrendingUp,
  Waypoints,
} from "lucide-react";
import { api } from "@/lib/api";
import { HomeStats, DomainInfo, HomeDiagnosticsData } from "@/lib/types";
import { COMPLEXITY_LABELS, DOMAIN_COLORS } from "@/lib/constants";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
  PieChart,
  Pie,
  Cell,
} from "recharts";

const COMPLEXITY_COLORS: Record<string, string> = {
  minimal: "#86CCB0",
  standard: "#14805A",
  complex: "#084C36",
};

type ReportSection = "overview" | "domains" | "workflows" | "suggestions";

export default function EcosystemReport() {
  const locale = useLocale();
  const isEn = locale === "en";
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [domains, setDomains] = useState<DomainInfo[]>([]);
  const [diag, setDiag] = useState<HomeDiagnosticsData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);
  const [expandedDomain, setExpandedDomain] = useState<string | null>(null);
  const [activeSection, setActiveSection] = useState<ReportSection>("overview");

  useEffect(() => {
    async function load() {
      try {
        const [s, d, dg] = await Promise.all([
          api.getHomeStats(),
          api.getHomeDomains(),
          api.getHomeDiagnostics(),
        ]);
        setStats(s.data);
        setDomains(d.data);
        setDiag(dg);
      } catch {
        setError(true);
      } finally {
        setLoading(false);
      }
    }
    load();
  }, []);

  const barData = domains.map((d) => ({ name: d.name, 数量: d.count }));
  const complexityData =
    stats?.by_complexity?.map((c) => ({
      level: c.level,
      name: COMPLEXITY_LABELS[c.level] || c.level,
      value: c.count,
    })) || [];

  const domainTotal = domains.reduce((sum, d) => sum + d.count, 0) || 1;
  const align = diag?.sanbao_alignment || {};

  const liveFindings = diag
    ? [
        {
          type: "市场供给",
          Icon: Package,
          title: `Sanbao 377 目录已自动消歧 ${(align["already-in-lute"] || 0) + (align.governed || 0) + (align.resolved || 0)} 项，剩余 ${align.ambiguous || 0} 项多版本待优选`,
          desc: `其中 ${align["already-in-lute"] || 0} 项已确认与本仓现有正式技能同源桥接，避免重复物化污染路由空间；${align.missing || 0} 项上游缺失待确认退役。`,
        },
        {
          type: "路由基准",
          Icon: Waypoints,
          title: `词法路由基准 Hit@1 为 ${diag.routing.hit_at_1 != null ? `${(diag.routing.hit_at_1 * 100).toFixed(1)}%` : "—"}，残留 ${diag.routing.n_misses} 例近义歧义`,
          desc: "残留未命中集中在母婴私有版与通用版 Listing、价格监控三件套及知识分块相邻技能，建议结合 Sanbao 交互上下文二级消歧。",
        },
        {
          type: "运行治理",
          Icon: ShieldAlert,
          title: `显式 Runtime Policy 已覆盖 ${diag.governance.policy_classified}/${diag.total_skills} 个技能，Typed Contract 覆盖 ${diag.governance.typed_contracts}/${diag.total_skills}`,
          desc: "其余技能在 SkillRunner 中保持 fail-closed 默认拦截；仅作为提示词编排包下发至 Sanbao 时免代码执行风险。",
        },
        {
          type: "专家归位",
          Icon: TrendingUp,
          title: `已归位至 Sanbao 53 数字员工的正式技能达 ${diag.governance.expert_bridged}/${diag.total_skills}`,
          desc: `生命周期池当前包含正式生产 ${diag.lifecycle_counts.production ?? diag.total_skills} 项、孵化区 ${diag.lifecycle_counts.incubation ?? 0} 项、归档 ${diag.lifecycle_counts.archive ?? 0} 项。`,
        },
      ]
    : [];

  const sections: { id: ReportSection; label: string }[] = [
    { id: "overview", label: isEn ? "Overview Charts" : "总览图表" },
    { id: "domains", label: isEn ? "Domain Breakdown" : "领域深度" },
    { id: "workflows", label: isEn ? "Live Workflows" : "工作流实况" },
    { id: "suggestions", label: isEn ? "Live Governance Findings" : "实时治理洞察" },
  ];

  return (
    <>
      <div className="page-header">
        <h1>{isEn ? "Ecosystem Telemetry Report" : "生态报告"}</h1>
        <p className="lead">
          {isEn
            ? "100% live metrics aggregated from skills_structure.csv, skill_runtime_registry.yaml, routing_rules.yaml, and sanbao-alignment.json."
            : "全部图表、链路规模与治理洞察均由仓库实时索引、路由规则与 Sanbao 对齐账本动态计算。"}
        </p>
      </div>

      {loading ? (
        <div className="stats-row">
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="skeleton" style={{ height: 88 }} />
          ))}
        </div>
      ) : error || !stats ? (
        <div className="empty-state">
          <h2>
            <span className="empty-title-inline">
              <AlertTriangle size={18} />
              {isEn ? "Backend Telemetry Unavailable" : "无法连接后端服务"}
            </span>
          </h2>
          <p>{isEn ? "Ensure FastAPI server is running." : "请确认后端服务已启动。"}</p>
        </div>
      ) : (
        <>
          <div className="stats-row">
            <div className="stat-card">
              <div className="val tabular-nums">{stats.total_skills}</div>
              <div className="label">{isEn ? "Production Skills" : "生产级 Skills"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">{stats.total_hubs}</div>
              <div className="label">{isEn ? "Hub Orchestrators" : "Hub 编排器"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">{stats.total_routes}</div>
              <div className="label">{isEn ? "Routing Rules" : "路由规则"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">{stats.total_workflows}</div>
              <div className="label">{isEn ? "Named Workflows" : "核心工作流"}</div>
            </div>
          </div>

          <div className="report-section-tabs" aria-label="生态报告分区">
            {sections.map((section) => (
              <button
                key={section.id}
                type="button"
                className={activeSection === section.id ? "active" : ""}
                onClick={() => setActiveSection(section.id)}
              >
                {section.label}
              </button>
            ))}
          </div>

          {activeSection === "overview" && (
            <div className="detail-grid">
              <section className="detail-section">
                <div className="section-title-row">
                  <h2>
                    <BarChart3 size={15} />
                    {isEn ? "Skills by Business Domain" : "领域 Skill 数量分布"}
                  </h2>
                </div>
                <div className="chart-box">
                  <ResponsiveContainer>
                    <BarChart data={barData} margin={{ top: 8, right: 8, left: -12, bottom: 0 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="rgba(11, 25, 20, 0.08)" />
                      <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#263B32" }} interval={0} />
                      <YAxis tick={{ fontSize: 11, fill: "#526B60" }} />
                      <Tooltip
                        contentStyle={{
                          fontSize: 12,
                          borderRadius: 8,
                          border: "1px solid rgba(11, 25, 20, 0.12)",
                        }}
                      />
                      <Bar dataKey="数量" fill="#0D6E4F" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </section>

              <section className="detail-section">
                <div className="section-title-row">
                  <h2>
                    <PieChartIcon size={15} />
                    {isEn ? "Complexity Distribution" : "复杂度等级占比"}
                  </h2>
                </div>
                <div className="chart-box">
                  <ResponsiveContainer>
                    <PieChart>
                      <Pie
                        data={complexityData}
                        cx="50%"
                        cy="50%"
                        innerRadius={56}
                        outerRadius={96}
                        paddingAngle={3}
                        dataKey="value"
                        label={({ name, value }) => `${name}: ${value}`}
                        labelLine={{ stroke: "#526B60" }}
                      >
                        {complexityData.map((entry) => (
                          <Cell
                            key={entry.level}
                            fill={COMPLEXITY_COLORS[entry.level] || "#0D6E4F"}
                          />
                        ))}
                      </Pie>
                      <Tooltip
                        contentStyle={{
                          fontSize: 12,
                          borderRadius: 8,
                          border: "1px solid rgba(11, 25, 20, 0.12)",
                        }}
                      />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              </section>
            </div>
          )}

          {activeSection === "domains" && (
            <section className="detail-section">
              <div className="section-title-row">
                <h2>
                  <ClipboardList size={15} />
                  {isEn ? "Domain Depth & Representative Operators" : "业务域能力深度与代表算子"}
                </h2>
                <span className="tabular-nums">共 {domains.length} 个域</span>
              </div>
              <div className="eco-domain-list">
                {domains.map((d) => {
                  const isExpanded = expandedDomain === d.name;
                  const pct = ((d.count / domainTotal) * 100).toFixed(1);
                  const color = DOMAIN_COLORS[d.name] || "#0D6E4F";
                  return (
                    <div key={d.name} className="eco-domain-item">
                      <button
                        type="button"
                        onClick={() => setExpandedDomain(isExpanded ? null : d.name)}
                        className="eco-domain-trigger"
                        aria-expanded={isExpanded}
                      >
                        <span className="domain-dot" style={{ background: color }} />
                        <div className="eco-domain-main">
                          <div className="eco-domain-head">
                            <strong>{d.name}</strong>
                            <span className="tag tabular-nums">{d.count} Skills</span>
                            <span className="eco-domain-pct tabular-nums">{pct}%</span>
                          </div>
                          <div className="eco-domain-bar-track">
                            <div className="eco-domain-bar-fill" style={{ width: `${pct}%`, background: color }} />
                          </div>
                        </div>
                        <ChevronDown size={16} className={isExpanded ? "filter-chevron open" : "filter-chevron"} />
                      </button>
                      {isExpanded && (
                        <div className="eco-domain-body">
                          <p>
                            {d.hub ? (
                              <>
                                领域 Hub 编排器: <span className="mono-id">{d.hub}</span>
                              </>
                            ) : (
                              "独立算子域，按需被跨领域链路调用"
                            )}
                          </p>
                          <div className="eco-domain-tags">
                            {d.skills.slice(0, 8).map((s) => (
                              <span key={s.name} className="tag mono-id">
                                {s.name}
                              </span>
                            ))}
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </section>
          )}

          {activeSection === "workflows" && diag && (
            <div className="workflow-grid">
              {diag.workflows.map((wf) => (
                <div key={wf.id} className="workflow-card">
                  <div className="workflow-card-top">
                    <span className="mono-tag">{wf.domain}</span>
                    <span className="tag">实时配置</span>
                  </div>
                  <h2>{wf.name}</h2>
                  <p className="wc-desc">{wf.description}</p>
                  <div className="wc-stats tabular-nums">
                    <span>串联 {wf.skill_count} 个 Skill</span>
                    <span>绑定 {wf.route_count} 条路由规则</span>
                  </div>
                </div>
              ))}
            </div>
          )}

          {activeSection === "suggestions" && (
            <section className="detail-section">
              <div className="section-title-row">
                <h2>
                  <Lightbulb size={15} />
                  {isEn ? "Data-Backed Governance Insights" : "基于实时读数的治理洞察"}
                </h2>
                <span className="tag">动态生成</span>
              </div>
              <div className="eco-suggest-list">
                {liveFindings.map((item) => {
                  const { Icon } = item;
                  return (
                    <div key={item.title} className="eco-suggest-row">
                      <span className="eco-suggest-icon">
                        <Icon size={18} strokeWidth={2} />
                      </span>
                      <div className="eco-suggest-body">
                        <div className="eco-suggest-head">
                          <span className="tag">{item.type}</span>
                          <strong>{item.title}</strong>
                        </div>
                        <p>{item.desc}</p>
                      </div>
                    </div>
                  );
                })}
              </div>
            </section>
          )}
        </>
      )}
    </>
  );
}
