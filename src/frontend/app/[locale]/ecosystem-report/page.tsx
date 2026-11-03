"use client";
import { useState, useEffect } from "react";
import type { LucideIcon } from "lucide-react";
import {
  AlertTriangle,
  BarChart3,
  ChevronDown,
  ClipboardList,
  FileText,
  Lightbulb,
  Link2,
  Package,
  PieChart as PieChartIcon,
  Rocket,
  Scale,
  Search,
  TrendingUp,
  Zap,
} from "lucide-react";
import { api } from "@/lib/api";
import { HomeStats, DomainInfo } from "@/lib/types";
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

const WORKFLOW_ITEMS: { name: string; Icon: LucideIcon; skillCount: number; routeCount: number }[] = [
  { name: "选品决策链路", Icon: Search, skillCount: 18, routeCount: 12 },
  { name: "上市增长链路", Icon: Rocket, skillCount: 14, routeCount: 10 },
  { name: "运营优化链路", Icon: Zap, skillCount: 22, routeCount: 15 },
  { name: "供应链控制链路", Icon: Package, skillCount: 12, routeCount: 8 },
];

const IMPROVEMENTS: { type: string; Icon: LucideIcon; title: string; desc: string }[] = [
  {
    type: "覆盖",
    Icon: TrendingUp,
    title: "开发工具域 Skill 覆盖不足",
    desc: "当前开发工具域仅有少量模板能力，需补充 API 契约校验、结构化日志审计等工程算子。",
  },
  {
    type: "关联",
    Icon: Link2,
    title: "跨域路由链路待闭合",
    desc: "部分业务域之间缺少显式路由规则，需补充跨境电商 → 知识工程的可追溯桥接边。",
  },
  {
    type: "复杂度",
    Icon: Scale,
    title: "Complex 级别 Skill 占比偏高",
    desc: "复杂 Skill 占比超过 40%，后续应将长脚本拆分为单一职责的 Standard 算子以提升复用率。",
  },
  {
    type: "文档",
    Icon: FileText,
    title: "双语触发词覆盖不均衡",
    desc: "部分英文场景下的 negative_triggers 声明尚未补齐，需按 CSO 规范完善双语触发边界。",
  },
];

type DomainDetail = { count: number; topSkills: string[]; hub: string | null };
type ReportSection = "overview" | "domains" | "workflows" | "suggestions";

const REPORT_SECTIONS: { id: ReportSection; label: string }[] = [
  { id: "overview", label: "总览图表" },
  { id: "domains", label: "领域深度" },
  { id: "workflows", label: "工作流效力" },
  { id: "suggestions", label: "演进建议" },
];

const FALLBACK_DOMAIN_DETAILS: Record<string, DomainDetail> = {
  "跨境电商": { count: 64, topSkills: ["cbec-market-viability-auditor", "cbec-customer-voice-analyzer", "cbec-category-sourcing-report"], hub: "ecom-main-hub" },
  "知识工程": { count: 5, topSkills: ["kee-semantic-document-chunker", "kee-mece-knowledge-extractor", "kee-taxonomy-normalizer"], hub: "kee-knowledge-hub" },
  "Skill管理": { count: 5, topSkills: ["lute-skills-creator", "lute-skills-eval", "lute-skills-opt"], hub: "lute-skills-creator" },
  "数据分析": { count: 2, topSkills: ["da-ecom-insights", "da-voc-sentiment-analyzer"], hub: null },
  "数据洞察": { count: 1, topSkills: ["da-social-sentiment-tracker"], hub: null },
  "开发工具": { count: 3, topSkills: ["dev-skill-template"], hub: null },
  "文档处理": { count: 2, topSkills: ["ecom-csv-processor"], hub: null },
};

export default function EcosystemReport() {
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [domains, setDomains] = useState<DomainInfo[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);
  const [expandedDomain, setExpandedDomain] = useState<string | null>(null);
  const [currentDate, setCurrentDate] = useState("");
  const [activeSection, setActiveSection] = useState<ReportSection>("overview");

  useEffect(() => {
    setCurrentDate(
      new Date().toLocaleDateString("zh-CN", {
        year: "numeric",
        month: "long",
        day: "numeric",
      })
    );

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

  const barData =
    domains.length > 0
      ? domains.map((d) => ({ name: d.name, 数量: d.count }))
      : [
          { name: "跨境电商", 数量: 64 },
          { name: "知识工程", 数量: 5 },
          { name: "Skill管理", 数量: 5 },
          { name: "开发工具", 数量: 3 },
          { name: "文档处理", 数量: 2 },
          { name: "数据分析", 数量: 2 },
        ];

  const complexityData =
    stats?.by_complexity?.map((c) => ({
      name: COMPLEXITY_LABELS[c.level] || c.level,
      value: c.count,
    })) || [
      { name: "轻量", value: 12 },
      { name: "标准", value: 36 },
      { name: "复杂", value: 33 },
    ];

  const domainDetails: Record<string, DomainDetail> =
    domains.length > 0
      ? domains.reduce<Record<string, DomainDetail>>((acc, d) => {
          acc[d.name] = {
            count: d.count,
            topSkills: d.skills.slice(0, 4).map((s) => s.name),
            hub: d.hub,
          };
          return acc;
        }, {})
      : FALLBACK_DOMAIN_DETAILS;
  const domainTotal = Object.values(domainDetails).reduce((sum, d) => sum + d.count, 0) || 1;

  return (
    <>
      <div className="page-header">
        <h1>生态报告</h1>
        <p className="lead">统计快照日期: {currentDate || "加载中"}</p>
        <p className="source-note">
          数据边界：总览与领域分布来自实时索引；工作流效力与演进建议为规划复盘口径。
        </p>
      </div>

      {loading ? (
        <div className="stats-row">
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="skeleton" style={{ height: 88 }} />
          ))}
        </div>
      ) : error ? (
        <div className="empty-state">
          <h2>
            <span className="empty-title-inline">
              <AlertTriangle size={18} />无法连接后端服务
            </span>
          </h2>
          <p>请确认后端服务已启动 (http://localhost:8000)</p>
        </div>
      ) : stats ? (
        <div className="stats-row">
          <div className="stat-card">
            <div className="val tabular-nums">{stats.total_skills}</div>
            <div className="label">生产级 Skills</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">{stats.total_hubs}</div>
            <div className="label">Hub 编排器</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">{stats.total_routes}</div>
            <div className="label">路由规则</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">{stats.total_workflows}</div>
            <div className="label">核心工作流</div>
          </div>
        </div>
      ) : null}

      <div className="report-section-tabs" aria-label="生态报告分区">
        {REPORT_SECTIONS.map((section) => (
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
                <BarChart3 size={15} />领域 Skill 数量分布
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
                <PieChartIcon size={15} />复杂度等级占比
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
                        key={entry.name}
                        fill={
                          COMPLEXITY_COLORS[
                            entry.name === "轻量"
                              ? "minimal"
                              : entry.name === "标准"
                              ? "standard"
                              : "complex"
                          ] || "#0D6E4F"
                        }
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
              <ClipboardList size={15} />业务域能力深度与代表算子
            </h2>
            <span className="tabular-nums">共 {Object.keys(domainDetails).length} 个域</span>
          </div>
          <div className="eco-domain-list">
            {Object.entries(domainDetails).map(([name, detail]) => {
              const isExpanded = expandedDomain === name;
              const pct = ((detail.count / domainTotal) * 100).toFixed(1);
              const color = DOMAIN_COLORS[name] || "#0D6E4F";
              return (
                <div key={name} className="eco-domain-item">
                  <button
                    type="button"
                    onClick={() => setExpandedDomain(isExpanded ? null : name)}
                    className="eco-domain-trigger"
                    aria-expanded={isExpanded}
                  >
                    <span className="domain-dot" style={{ background: color }} />
                    <div className="eco-domain-main">
                      <div className="eco-domain-head">
                        <strong>{name}</strong>
                        <span className="tag tabular-nums">{detail.count} Skills</span>
                        <span className="eco-domain-pct tabular-nums">{pct}%</span>
                      </div>
                      <div className="eco-domain-bar-track">
                        <div className="eco-domain-bar-fill" style={{ width: `${pct}%`, background: color }} />
                      </div>
                    </div>
                    <ChevronDown
                      size={16}
                      className={isExpanded ? "filter-chevron open" : "filter-chevron"}
                    />
                  </button>
                  {isExpanded && (
                    <div className="eco-domain-body">
                      <p>
                        {detail.hub ? (
                          <>
                            领域 Hub 编排器: <span className="mono-id">{detail.hub}</span>
                          </>
                        ) : (
                          "独立算子域，按需被跨领域链路调用"
                        )}
                      </p>
                      <div className="eco-domain-tags">
                        {detail.topSkills.map((s) => (
                          <span key={s} className="tag mono-id">
                            {s}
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

      {activeSection === "workflows" && (
        <div className="workflow-grid">
          {WORKFLOW_ITEMS.map((wf) => {
            const { Icon } = wf;
            return (
              <div key={wf.name} className="workflow-card">
                <div className="workflow-card-top">
                  <span className="wc-icon">
                    <Icon size={18} strokeWidth={2} />
                  </span>
                  <span className="tag">评估基线</span>
                </div>
                <h2>{wf.name}</h2>
                <p className="wc-desc">覆盖从数据接入、指标计算到裁决报告输出的端到端决策链路。</p>
                <div className="wc-stats tabular-nums">
                  <span>串联 {wf.skillCount} 个 Skill</span>
                  <span>覆盖 {wf.routeCount} 条路由规则</span>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {activeSection === "suggestions" && (
        <section className="detail-section">
          <div className="section-title-row">
            <h2>
              <Lightbulb size={15} />架构与资产演进建议
            </h2>
            <span className="tag">治理复盘</span>
          </div>
          <div className="eco-suggest-list">
            {IMPROVEMENTS.map((item) => {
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
  );
}
