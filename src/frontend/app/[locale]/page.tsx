"use client";
import { useState, useEffect } from "react";
import { useTranslations } from "next-intl";
import Link from "next/link";
import { api } from "@/lib/api";
import { HomeStats, DomainInfo, Skill } from "@/lib/types";
import { DOMAIN_COLORS, DOMAIN_ICONS } from "@/lib/constants";

const QUICK_PILLS = [
  { label: "选品决策", color: "#059669", href: "/workflows/product-selection" },
  { label: "上市增长", color: "#B68A35", href: "/workflows/gtm-launch" },
  { label: "运营优化", color: "#0891B2", href: "/workflows/operations-optimization" },
  { label: "供应链", color: "#1E40AF", href: "/workflows/supply-chain" },
  { label: "Skill 创建", color: "#111827", href: "/catalog" },
  { label: "知识工程", color: "#64748B", href: "/catalog?domain=知识工程" },
];

const BIZ_CARDS = [
  { href: "/workflows/operations-optimization", icon: "PL", color: "#0891B2", title: "提升广告 ROI / 归因准确性", tag: "广告优化", desc: "识别无效预算、纠正渠道归因偏差、实现数据驱动的广告优化", skill: "so-amazon-ppc-analyzer" },
  { href: "/workflows/supply-chain", icon: "SC", color: "#1E40AF", title: "FBA 库存健康 / 头程优化", tag: "FBA 运营", desc: "长库龄清仓 + 头程路线成本优化 + 旺季备货计划", skill: "scm-inventory-forecaster" },
  { href: "/catalog/cbec-customer-voice-analyzer", icon: "VP", color: "#7C3AED", title: "竞品差评 → 新品机会挖掘", tag: "VOC 分析", desc: "竞品 1-3 星差评是最好的免费 R&D，新品成功率大幅提升", skill: "cbec-customer-voice-analyzer" },
  { href: "/catalog/da-voc-sentiment-analyzer", icon: "VO", color: "#B68A35", title: "分析用户评价 / 发现产品痛点", tag: "评价分析", desc: "多语言 VOC 挖掘、差评根因归类、产品改进信号提取", skill: "da-voc-sentiment-analyzer" },
  { href: "/workflows/product-selection", icon: "NP", color: "#059669", title: "评估新品 / 新市场机会", tag: "选品扫描", desc: "市场规模估算、竞品情报采集、选品可行性综合评分", skill: "pp-product-research-matrix" },
  { href: "/catalog/cbec-category-sourcing-report", icon: "CR", color: "#D97706", title: "品类可行性分析 / 选品报告", tag: "品类报告", desc: "全球趋势、价格段、用户痛点和供应链评估一站式报告", skill: "cbec-category-sourcing-report" },
  { href: "/catalog/da-ecom-insights", icon: "AN", color: "#059669", title: "电商销售复盘 / KPI 诊断", tag: "经营分析", desc: "从订单 CSV 到 KPI 树拆解、红绿信号标注、行动建议", skill: "da-ecom-insights" },
  { href: "/catalog/scm-supplier-evaluator", icon: "SE", color: "#1E40AF", title: "供应商评估 / 1688 调查", tag: "供应商管理", desc: "供应商画像、风险评估、验厂准备和准入决策支持", skill: "scm-supplier-evaluator" },
  { href: "/catalog/cbec-market-viability-auditor", icon: "MV", color: "#DC2626", title: "新品 Go/No-Go 裁决", tag: "可行性审计", desc: "在风险、利润、品类生命周期和品牌匹配之间做严格裁决", skill: "cbec-market-viability-auditor" },
  { href: "/catalog/lute-skills-creator", icon: "LC", color: "#7C3AED", title: "创建新的 Agent Skill", tag: "Skill 工程", desc: "Iron Law Testing + CSO 优化，10 步创建生产级 Skill", skill: "lute-skills-creator" },
  { href: "/catalog/kee-semantic-document-chunker", icon: "KD", color: "#1E40AF", title: "长文档智能分块 / 知识提取", tag: "知识工程", desc: "语义感知的文档分块，保持章节和段落完整性", skill: "kee-semantic-document-chunker" },
  { href: "/catalog/ecom-csv-processor", icon: "EP", color: "#0891B2", title: "订单 CSV 清洗 / 标准化", tag: "数据处理", desc: "字段映射、数据清洗、异常检测，为下游分析准备干净数据", skill: "ecom-csv-processor" },
];

export default function Home() {
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [domains, setDomains] = useState<DomainInfo[]>([]);
  const [activeTab, setActiveTab] = useState("biz");
  const [loading, setLoading] = useState(true);
  const t = useTranslations("home");
  const [error, setError] = useState(false);

  useEffect(() => {
    async function load() {
      try {
        const [s, d] = await Promise.all([api.getHomeStats(), api.getHomeDomains()]);
        setStats(s.data);
        setDomains(d.data);
      } catch (e) { console.error("Failed to load home data", e); setError(true); }
      finally { setLoading(false); }
    }
    load();
  }, []);

  return (
    <>
      {/* Hero */}
      <section className="hero">
        <span className="hero-badge">
          {error ? "⚠️ 无法连接后端服务" : loading ? "加载中..." : t("hero_badge", {skills: stats?.total_skills ?? 81, hubs: stats?.total_hubs ?? 5, routes: stats?.total_routes ?? 48})}
        </span>
        <h1>让每一个业务问题上链解决</h1>
        <p className="lead">
          路特星链是 AI Agent Skill 操作系统。从选品决策到供应链控制，从品牌营销到知识工程——
          每一个业务问题都有一条可追溯、可验证、可优化的 Skill 链路。不是数据看板，不是文件目录，是让业务自动运转的决策引擎。
        </p>
        <div className="hero-ctas">
          <Link href="/catalog" className="btn-primary">探索星链广场 →</Link>
          <Link href="/workflows" className="btn-secondary">查看业务连廊 →</Link>
        </div>
        <div className="hero-pills">
          {QUICK_PILLS.map((p) => (
            <Link key={p.label} href={p.href} className="pill" style={{ borderColor: p.color + "40", color: p.color, background: p.color + "10" }}>
              {p.label}
            </Link>
          ))}
        </div>

        {/* Role Tabs */}
        <div className="hero-tabs">
          <button className={`tab-btn ${activeTab === "biz" ? "active" : ""}`} onClick={() => setActiveTab("biz")}>业务负责人 / 运营</button>
          <button className={`tab-btn ${activeTab === "creator" ? "active" : ""}`} onClick={() => setActiveTab("creator")}>Skill 创建者</button>
          <button className={`tab-btn ${activeTab === "tech" ? "active" : ""}`} onClick={() => setActiveTab("tech")}>技术决策层</button>
        </div>
      </section>

      {/* Tab Content */}
      <div className={`tab-panel ${activeTab === "biz" ? "active" : ""}`}>
        <h2 style={{ fontSize: 20, fontWeight: 800, marginBottom: 4 }}>从业务问题出发</h2>
        <p style={{ color: "var(--muted)", marginBottom: 16, fontSize: 13 }}>选择你正在面对的挑战，直达对应的 Skill 路径与工作流。</p>
        <div className="biz-grid">
          {BIZ_CARDS.map((card) => (
            <Link key={card.title} href={card.href} className="biz-card">
              <div className="biz-card-header">
                <span className="biz-icon" style={{ background: card.color }}>{card.icon}</span>
                <div className="biz-body">
                  <div>
                    <strong>{card.title}</strong>
                    <span className="biz-tag">{card.tag}</span>
                  </div>
                  <p>{card.desc}</p>
                </div>
              </div>
            </Link>
          ))}
        </div>
      </div>

      <div className={`tab-panel ${activeTab === "creator" ? "active" : ""}`}>
        <h2 style={{ fontSize: 20, fontWeight: 800, marginBottom: 4 }}>Skill 创建者视角</h2>
        <p style={{ color: "var(--muted)", marginBottom: 16, fontSize: 13 }}>
          从需求分析到评估优化，完整的 10 步 Skill 创建闭环。基于 Universal Skill Schema 标准。
        </p>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 14 }}>
          {[
            { phase: "Phase 0", title: "方法论审计", desc: "同质化检测 + 竞争壁垒评估，确保 Skill 值得存在" },
            { phase: "Phase 1-3", title: "Iron Law RED", desc: "验证没有该 Skill 时 agent 会失败，建立基线" },
            { phase: "Phase 4-6", title: "实现 + GREEN", desc: "编写 SKILL.md + 最小修复 + 资源文件" },
            { phase: "Phase 7-8", title: "验证 + REFACTOR", desc: "运行 validate-skill.py + 压力测试 + 加固闭环" },
            { phase: "Phase 9", title: "评估优化循环", desc: "lute-skills-eval → lute-skills-opt → 评分 >= 85" },
            { phase: "Phase 10", title: "发布 + 桥接", desc: "转换为 GPT/MiniMax 格式，打包发布" },
          ].map((p) => (
            <div key={p.title} className="detail-section">
              <span className="tag" style={{ marginBottom: 8, display: "inline-block" }}>{p.phase}</span>
              <h3>{p.title}</h3>
              <p style={{ fontSize: 13, color: "var(--muted)" }}>{p.desc}</p>
            </div>
          ))}
        </div>
      </div>

      <div className={`tab-panel ${activeTab === "tech" ? "active" : ""}`}>
        <h2 style={{ fontSize: 20, fontWeight: 800, marginBottom: 4 }}>AI 能力建设路线图</h2>
        <p style={{ color: "var(--muted)", marginBottom: 16, fontSize: 13 }}>三阶段演进路径，从基础能力到生态化。</p>
        <div>
          <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-1)" }}>
            <h3>Phase 1: 基础能力 ✅</h3>
            <div className="roadmap-items">
              <div className="roadmap-item"><span className="icon">✅</span> 81 个生产级 Skill 入库</div>
              <div className="roadmap-item"><span className="icon">✅</span> 全部 Skill 可执行脚本化 (249 文件, 46K+ 行)</div>
              <div className="roadmap-item"><span className="icon">✅</span> 5 大 Hub 编排器 + 48 条路由规则</div>
              <div className="roadmap-item"><span className="icon">✅</span> Universal Skill Schema v1.1.0 + 六维评估 + 自动优化</div>
              <div className="roadmap-item"><span className="icon">✅</span> 71 节点知识图谱 + Iron Law Testing 标准化</div>
            </div>
          </div>
          <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-2)" }}>
            <h3>Phase 2: 产品化 🔨</h3>
            <div className="roadmap-items">
              <div className="roadmap-item"><span className="icon">🔨</span> 路特星链 Web 平台 (进行中)</div>
              <div className="roadmap-item"><span className="icon">📋</span> SkillRunner 执行引擎</div>
              <div className="roadmap-item"><span className="icon">📋</span> Workspace + WorkflowRun 数据持久化</div>
              <div className="roadmap-item"><span className="icon">📋</span> 链上对话 (意图路由 + Skill 推荐)</div>
            </div>
          </div>
          <div className="roadmap-phase" style={{ borderLeft: "4px solid var(--phase-3)" }}>
            <h3>Phase 3: 生态化</h3>
            <div className="roadmap-items">
              <div className="roadmap-item"><span className="icon">📋</span> 外部 API 适配器 (Amazon / Reddit / YouTube)</div>
              <div className="roadmap-item"><span className="icon">📋</span> 多租户 + 团队协作 + Skill 市场</div>
              <div className="roadmap-item"><span className="icon">📋</span> 自动触发 (定时巡检 + 异常自动执行)</div>
            </div>
          </div>
        </div>
      </div>

      {/* Six Domains */}
      <h2 style={{ fontSize: 20, fontWeight: 800, margin: "28px 0 4px" }}>六大能力域</h2>
      <p style={{ color: "var(--muted)", marginBottom: 16, fontSize: 13 }}>
        每个域由对应的 Hub 编排器统一调度，形成完整的业务决策链路。
      </p>
      <div className="domain-grid">
        {loading ? (
          [1, 2, 3, 4, 5, 6].map((i) => (
            <div key={i} className="domain-card">
              <div className="skeleton" style={{ width: 40, height: 40, marginBottom: 12 }} />
              <div className="skeleton" style={{ width: "60%", height: 18, marginBottom: 4 }} />
              <div className="skeleton" style={{ width: "40%", height: 28, marginBottom: 8 }} />
              <div className="skeleton" style={{ width: "80%", height: 14 }} />
            </div>
          ))
        ) : domains.length === 0 ? (
          <div className="empty-state" style={{ gridColumn: "1/-1" }}>
            <h3>无法加载领域数据</h3>
            <p>请确认后端服务已启动 (http://localhost:8000)</p>
          </div>
            </div>
          ))
        ) : (
          domains.map((d) => (
            <Link key={d.name} href={`/catalog?domain=${encodeURIComponent(d.name)}`} className="domain-card">
              <div className="domain-card-icon" style={{ background: (d.color || "#64748B") + "15", color: d.color }}>
                {DOMAIN_ICONS[d.name] || "📦"}
              </div>
              <h3>{d.name}</h3>
              <div className="count" style={{ color: d.color }}>{d.count}</div>
              <div className="hub-name">{d.hub ? `编排: ${d.hub}` : `${d.count} 个独立 Skill`}</div>
              <div className="skill-tags">
                {d.skills.slice(0, 3).map((s) => (
                  <span key={s.name} className="tag">{s.name}</span>
                ))}
                {d.skills.length > 3 && <span className="tag">+{d.skills.length - 3}</span>}
              </div>
            </Link>
          ))
        )}
      </div>

      {/* Stats Row */}
      {!loading && !error && stats && (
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
      )}
    </>
  );
}
