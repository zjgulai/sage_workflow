"use client";
import { useState, useEffect } from "react";
import { api } from "@/lib/api";
import { HomeStats, DomainInfo } from "@/lib/types";
import { DOMAIN_ICONS, COMPLEXITY_LABELS, DOMAIN_COLORS } from "@/lib/constants";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  PieChart, Pie, Cell,
} from "recharts";

const COMPLEXITY_COLORS: Record<string, string> = {
  minimal: "#93C5FD",
  standard: "#3B82F6",
  complex: "#1E40AF",
};

const WORKFLOW_ITEMS = [
  { name: "选品决策", icon: "🔍", skillCount: 18, routeCount: 12 },
  { name: "上市增长", icon: "🚀", skillCount: 14, routeCount: 10 },
  { name: "运营优化", icon: "⚡", skillCount: 22, routeCount: 15 },
  { name: "供应链", icon: "📦", skillCount: 12, routeCount: 8 },
];

const IMPROVEMENTS = [
  { type: "覆盖", icon: "📈", title: "开发工具域 Skill 覆盖不足", desc: "当前开发工具域仅有 1 个 Skill，建议补充 API 集成、日志分析等实用工具" },
  { type: "关联", icon: "🔗", title: "跨域路由链路尚不完整", desc: "部分业务域之间缺少路由规则，建议补充跨境电商→知识工程的 Skill 链路" },
  { type: "复杂度", icon: "⚖️", title: "Complex 级别 Skill 占比偏高", desc: "当前复杂 Skill 占比超过 40%，建议拆分为更小的标准 Skill，提升复用性" },
  { type: "文档", icon: "📝", title: "部分 Skill 文档未覆盖非中文场景", desc: "多语言环境和国际化场景的触发条件描述不足，建议补充中英文双语 frontmatter" },
];

// Mock detailed domain info for "领域深度" expandable sections
const DOMAIN_DETAILS: Record<string, { count: number; topSkills: string[]; hub: string | null }> = {
  "跨境电商":   { count: 26, topSkills: ["cbec-market-viability-auditor", "cbec-customer-voice-analyzer", "cbec-category-sourcing-report"], hub: "CBEC Hub" },
  "知识工程":   { count: 10, topSkills: ["kee-semantic-document-chunker", "kee-mece-knowledge-extractor", "kee-taxonomy-normalizer"], hub: "KEE Hub" },
  "Skill管理":  { count: 5, topSkills: ["lute-skills-creator", "lute-skills-eval", "lute-skills-opt"], hub: "Lute Hub" },
  "数据分析":   { count: 12, topSkills: ["da-ecom-insights", "da-voc-sentiment-analyzer", "da-amazon-sorftime-research"], hub: null },
  "数据洞察":   { count: 8, topSkills: ["da-social-sentiment-tracker", "da-ecom-insights"], hub: null },
  "开发工具":   { count: 1, topSkills: ["dev-skill-template"], hub: null },
  "文档处理":   { count: 4, topSkills: ["kee-semantic-document-chunker", "ecom-csv-processor"], hub: null },
};

const DOMAIN_TOTAL = Object.values(DOMAIN_DETAILS).reduce((sum, d) => sum + d.count, 0);

export default function EcosystemReport() {
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [domains, setDomains] = useState<DomainInfo[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);
  const [expandedDomain, setExpandedDomain] = useState<string | null>(null);
  const currentDate = new Date().toLocaleDateString("zh-CN", {
    year: "numeric", month: "long", day: "numeric",
  });

  useEffect(() => {
    async function load() {
      try {
        const [s, d] = await Promise.all([api.getHomeStats(), api.getHomeDomains()]);
        setStats(s.data);
        setDomains(d.data);
      } catch {
        setError(true);
      } finally {
        setLoading(false);
      }
    }
    load();
  }, []);

  const barData = domains.length > 0
    ? domains.map(d => ({ name: d.name, 数量: d.count }))
    : [
        { name: "跨境电商", 数量: 26 },
        { name: "知识工程", 数量: 10 },
        { name: "数据分析", 数量: 12 },
        { name: "数据洞察", 数量: 8 },
        { name: "Skill管理", 数量: 5 },
        { name: "开发工具", 数量: 1 },
        { name: "文档处理", 数量: 4 },
      ];

  const complexityData = stats?.by_complexity?.map(c => ({
    name: COMPLEXITY_LABELS[c.level] || c.level,
    value: c.count,
  })) || [
    { name: "轻量", value: 12 },
    { name: "标准", value: 36 },
    { name: "复杂", value: 33 },
  ];

  return (
    <>
      <div className="page-header">
        <h1>生态报告 · 路特星链</h1>
        <p className="lead">生成时间: {currentDate}</p>
      </div>

      {/* Stat Cards */}
      {loading ? (
        <div className="stats-row">
          {[1, 2, 3, 4].map(i => (
            <div key={i} className="skeleton" style={{ height: 88 }} />
          ))}
        </div>
      ) : error ? (
        <div className="empty-state">
          <h3>⚠️ 无法连接后端服务</h3>
          <p>请确认后端服务已启动 (http://localhost:8000)</p>
        </div>
      ) : stats ? (
        <div className="stats-row">
          <div className="stat-card">
            <div className="val">{stats.total_skills}</div>
            <div className="label">生产级 Skills</div>
          </div>
          <div className="stat-card">
            <div className="val">{stats.total_hubs}</div>
            <div className="label">Hub 编排器</div>
          </div>
          <div className="stat-card">
            <div className="val">{stats.total_routes}</div>
            <div className="label">智能路由规则</div>
          </div>
          <div className="stat-card">
            <div className="val">{stats.total_workflows}</div>
            <div className="label">核心工作流</div>
          </div>
        </div>
      ) : null}

      {/* Eco Panorama */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 28 }}>
        <div className="detail-section">
          <h3>📊 领域 Skill 分布</h3>
          <div style={{ width: "100%", height: 300 }}>
            <ResponsiveContainer>
              <BarChart data={barData} margin={{ top: 8, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#F3F4F6" />
                <XAxis dataKey="name" tick={{ fontSize: 11 }} interval={0} angle={-20} textAnchor="end" height={60} />
                <YAxis tick={{ fontSize: 11 }} />
                <Tooltip
                  contentStyle={{ fontSize: 12, borderRadius: 6, border: "1px solid var(--line)" }}
                />
                <Bar dataKey="数量" fill="#1E40AF" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
        <div className="detail-section">
          <h3>🍩 复杂度分布</h3>
          <div style={{ width: "100%", height: 300, display: "flex", alignItems: "center", justifyContent: "center" }}>
            <ResponsiveContainer>
              <PieChart>
                <Pie
                  data={complexityData}
                  cx="50%"
                  cy="50%"
                  innerRadius={60}
                  outerRadius={100}
                  paddingAngle={4}
                  dataKey="value"
                  label={({ name, value }) => `${name}: ${value}`}
                  labelLine={{ stroke: "#94A3B8" }}
                >
                  {complexityData.map(entry => (
                    <Cell key={entry.name} fill={COMPLEXITY_COLORS[entry.name === "轻量" ? "minimal" : entry.name === "标准" ? "standard" : "complex"] || "#64748B"} />
                  ))}
                </Pie>
                <Tooltip
                  contentStyle={{ fontSize: 12, borderRadius: 6, border: "1px solid var(--line)" }}
                />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Domain Depth */}
      <div className="detail-section" style={{ marginBottom: 28 }}>
        <h3>📋 领域深度</h3>
        {Object.entries(DOMAIN_DETAILS).map(([name, detail]) => {
          const isExpanded = expandedDomain === name;
          const pct = ((detail.count / DOMAIN_TOTAL) * 100).toFixed(1);
          const color = DOMAIN_COLORS[name] || "#64748B";
          return (
            <div key={name} style={{ borderBottom: "1px solid var(--line)" }}>
              <button
                onClick={() => setExpandedDomain(isExpanded ? null : name)}
                style={{
                  width: "100%", display: "flex", alignItems: "center", gap: 10,
                  padding: "12px 0", background: "none", border: "none", cursor: "pointer",
                  textAlign: "left", color: "inherit",
                }}
              >
                <span style={{ fontSize: 18 }}>{DOMAIN_ICONS[name] || "📦"}</span>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 2 }}>
                    <strong style={{ fontSize: 14 }}>{name}</strong>
                    <span className="tag" style={{ background: color + "15", color }}>{detail.count} Skills</span>
                    <span style={{ fontSize: 11, color: "var(--muted)" }}>({pct}%)</span>
                  </div>
                  <div style={{ width: "100%", height: 4, background: "var(--bg)", borderRadius: 2, overflow: "hidden" }}>
                    <div style={{ width: pct + "%", height: "100%", background: color, borderRadius: 2 }} />
                  </div>
                </div>
                <span style={{ fontSize: 12, color: "var(--muted)", transform: isExpanded ? "rotate(180deg)" : "none", transition: "transform .15s" }}>
                  ▼
                </span>
              </button>
              {isExpanded && (
                <div style={{ padding: "0 0 12px 36px" }}>
                  <p style={{ fontSize: 12, color: "var(--muted)", marginBottom: 6 }}>
                    {detail.hub ? `Hub 编排: ${detail.hub}` : "暂无 Hub 编排，独立运行"}
                  </p>
                  <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                    {detail.topSkills.map(s => (
                      <span key={s} className="tag" style={{ fontSize: 11 }}>{s}</span>
                    ))}
                  </div>
                </div>
              )}
            </div>
          );
        })}
      </div>

      {/* Workflow Efficacy */}
      <h3 style={{ fontSize: 13, fontWeight: 800, marginBottom: 12, color: "var(--ink-2)", textTransform: "uppercase", letterSpacing: ".5px" }}>
        🔗 工作流效力
      </h3>
      <div className="workflow-grid" style={{ marginBottom: 28 }}>
        {WORKFLOW_ITEMS.map(wf => (
          <div key={wf.name} className="workflow-card" style={{ cursor: "default" }}>
            <div className="wc-icon" style={{ background: "var(--accent-light)", color: "var(--accent)" }}>
              {wf.icon}
            </div>
            <h3>{wf.name}</h3>
            <p className="wc-desc">端到端业务决策链路</p>
            <div className="wc-stats">
              <span>{wf.skillCount} 个 Skill</span>
              <span>{wf.routeCount} 条路由</span>
            </div>
          </div>
        ))}
      </div>

      {/* Improvement Suggestions */}
      <div className="detail-section">
        <h3>💡 改进建议</h3>
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {IMPROVEMENTS.map(item => (
            <div
              key={item.title}
              style={{
                display: "flex", gap: 12, padding: "12px 14px",
                background: "var(--bg)", borderRadius: "var(--r-lg)",
              }}
            >
              <span style={{ fontSize: 20, flexShrink: 0 }}>{item.icon}</span>
              <div>
                <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 2 }}>
                  <span className="tag" style={{ background: "var(--accent-light)", color: "var(--accent)" }}>{item.type}</span>
                  <strong style={{ fontSize: 13 }}>{item.title}</strong>
                </div>
                <p style={{ fontSize: 12, color: "var(--muted)", lineHeight: 1.6 }}>{item.desc}</p>
              </div>
            </div>
          ))}
        </div>
      </div>
    </>
  );
}
