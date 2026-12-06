"use client";

import { useEffect, useMemo, useState } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import type { LucideIcon } from "lucide-react";
import {
  ArrowRight,
  FileText,
  GitBranch,
  Network,
  Play,
  Search,
  UploadCloud,
  Waypoints,
} from "lucide-react";
import { api } from "@/lib/api";
import { DomainInfo, HomeStats } from "@/lib/types";
import { DOMAIN_COLORS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";

type ProductCard = {
  title: string;
  description: string;
  href: string;
  cta: string;
  Icon: LucideIcon;
};

const PRODUCT_CARDS: ProductCard[] = [
  {
    title: "业务场景",
    description: "按业务域、技术类型和复杂度检索生产级 Skill 与输入输出契约。",
    href: "/catalog",
    cta: "浏览 Skill",
    Icon: Search,
  },
  {
    title: "业务连廊",
    description: "将选品、上市增长、运营优化和供应链组织成可验证的标准决策链路。",
    href: "/workflows",
    cta: "查看链路",
    Icon: GitBranch,
  },
  {
    title: "执行工作台",
    description: "创建工作区、上传业务 CSV、触发 SkillRunner 并沉淀可复查报告。",
    href: "/run",
    cta: "开始执行",
    Icon: Play,
  },
  {
    title: "知识图谱",
    description: "探查 84 个图谱节点、Hub 编排器与路由规则之间的真实依赖拓扑。",
    href: "/graph",
    cta: "打开图谱",
    Icon: Network,
  },
];

const SCENARIOS = [
  "竞品差评转新品机会",
  "FBA 库存和头程优化",
  "广告 ROAS 和归因复盘",
  "长文档知识结构化抽取",
];

const EXECUTION_NODES = [
  {
    step: "01",
    title: "解析业务问题与上下文",
    body: "按通用澄清或 VOC 候选策略，将自然语言目标拆解为结构化输入契约。",
  },
  {
    step: "02",
    title: "路由受控 Skill 链路",
    body: "基于 Runtime Registry 匹配 Hub 编排器、依赖节点与准入阈值。",
  },
  {
    step: "03",
    title: "输出可审计裁决报告",
    body: "完整保留 Go / Hold / No-Go 裁决、证据字典与后续行动队列。",
  },
];

const FALLBACK_DOMAINS: DomainInfo[] = [
  { name: "跨境电商", count: 64, skills: [], hub: "ecom-main-hub", color: "#0D6E4F" },
  { name: "知识工程", count: 5, skills: [], hub: "kee-knowledge-hub", color: "#0F766E" },
  { name: "Skill管理", count: 5, skills: [], hub: "lute-skills-creator", color: "#15803D" },
  { name: "开发工具", count: 3, skills: [], hub: null, color: "#4B6358" },
  { name: "文档处理", count: 2, skills: [], hub: null, color: "#B45309" },
  { name: "数据分析", count: 2, skills: [], hub: "da-ecom-insights", color: "#0E7490" },
];

export default function Home() {
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [domains, setDomains] = useState<DomainInfo[]>([]);
  const [loading, setLoading] = useState(true);
  const [hasError, setHasError] = useState(false);
  const locale = useLocale();
  const localized = (href: string) => withLocale(locale, href);

  useEffect(() => {
    let mounted = true;
    async function load() {
      try {
        const [statsResp, domainsResp] = await Promise.all([
          api.getHomeStats(),
          api.getHomeDomains(),
        ]);
        if (!mounted) return;
        setStats(statsResp.data);
        setDomains(domainsResp.data);
      } catch (e) {
        if (mounted) setHasError(true);
        console.error("Home data unavailable", e);
      } finally {
        if (mounted) setLoading(false);
      }
    }
    load();
    return () => {
      mounted = false;
    };
  }, []);

  const proof = useMemo(
    () => [
      { label: "生产级 Skills", value: stats?.total_skills ?? 81 },
      { label: "Hub 编排器", value: stats?.total_hubs ?? 5 },
      { label: "路由规则", value: stats?.total_routes ?? 48 },
      { label: "标准工作流", value: stats?.total_workflows ?? 4 },
    ],
    [stats]
  );

  const capabilityDomains = (domains.length ? domains : FALLBACK_DOMAINS).slice(0, 6);

  return (
    <div className="landing-page">
      <section className="landing-container landing-hero">
        <div className="hero-copy">
          <h1 className="hero-headline">
            <span>让业务问题直接</span>
            <span>进入可执行链路</span>
          </h1>
          <p className="hero-lead">
            从真实业务目标与数据文件出发，经 Fail-Closed 运行时注册表匹配 Skill 链路，执行脚本、沉淀证据并交付可复查的裁决报告。
          </p>
          <div className="hero-actions">
            <Link href={localized("/market")} className="btn-primary">
              {locale === "en" ? "Open Sanbao Skill Market" : "进入 Sanbao 技能市场"}
            </Link>
            <Link href={localized("/catalog")} className="btn-secondary">
              {locale === "en" ? "Browse Scenario Catalog" : "浏览业务场景"}
            </Link>
          </div>
          <div className="hero-proof" aria-label="平台规模">
            {proof.map((item) => (
              <div key={item.label} className="proof-item">
                <span className="proof-value tabular-nums">
                  {loading ? "—" : item.value}
                </span>
                <span className="proof-label">{item.label}</span>
              </div>
            ))}
          </div>
        </div>

        <aside className="hero-console" aria-label="Sage Store Workflow执行链路控制台">
          <div className="console-header">
            <span className="console-title">
              <Waypoints size={15} strokeWidth={2} />
              Runtime Control Plane
            </span>
            <span className={`console-status ${hasError ? "offline" : "online"}`}>
              <span className="status-dot" />
              {hasError ? "本地快照模式" : "实时索引已连接"}
            </span>
          </div>

          <div className="console-steps">
            <div className="console-step">
              <span className="console-step-icon">
                <UploadCloud size={16} strokeWidth={2} />
              </span>
              <div className="console-step-body">
                <strong>接入业务数据与目标</strong>
                <p>支持订单 CSV、竞品评论、Sorftime 导出表与长文档输入校验。</p>
              </div>
              <span className="mono-tag">INGEST</span>
            </div>
            <div className="console-step">
              <span className="console-step-icon">
                <Waypoints size={16} strokeWidth={2} />
              </span>
              <div className="console-step-body">
                <strong>编译路由与契约门禁</strong>
                <p>按 Catalog → Candidate → Activated 三层门禁匹配可执行链路。</p>
              </div>
              <span className="mono-tag">ROUTE</span>
            </div>
            <div className="console-step">
              <span className="console-step-icon">
                <FileText size={16} strokeWidth={2} />
              </span>
              <div className="console-step-body">
                <strong>产出证据链与裁决报告</strong>
                <p>每个结论绑定执行脚本、置信度评分与可导出的 PDF 报告。</p>
              </div>
              <span className="mono-tag">VERDICT</span>
            </div>
          </div>

          <div className="console-specs">
            <div>
              <span>Schema 标准</span>
              <strong className="mono-id">Universal v1.1</strong>
            </div>
            <div>
              <span>路由策略</span>
              <strong>Fail-Closed</strong>
            </div>
            <div>
              <span>兼容联盟</span>
              <strong>Claude · Kimi · Cursor</strong>
            </div>
          </div>
        </aside>
      </section>

      <section className="landing-container landing-section">
        <div className="section-heading">
          <h2>从一个业务问题，到一份可交付的裁决报告</h2>
          <p>拒绝黑盒对话，把每一次业务判断拆解为明确输入、受控执行与可追溯证据。</p>
        </div>
        <div className="workflow-showcase">
          <div className="scenario-panel">
            <h3>面向高频跨境与知识工程场景</h3>
            <p>直接从具体业务挑战切入，自动匹配领域 Hub 与下游分析器。</p>
            <div className="scenario-list">
              {SCENARIOS.map((scenario) => (
                <Link key={scenario} href={localized("/chat")} className="scenario-item">
                  <span>{scenario}</span>
                  <ArrowRight size={14} />
                </Link>
              ))}
            </div>
          </div>
          <div className="execution-strip">
            {EXECUTION_NODES.map((node) => (
              <div key={node.title} className="execution-node">
                <span className="execution-step-num tabular-nums">{node.step}</span>
                <strong>{node.title}</strong>
                <p>{node.body}</p>
              </div>
            ))}
          </div>
        </div>
      </section>

      <section className="landing-container landing-section">
        <div className="section-heading">
          <h2>四大核心工作区，覆盖完整操作路径</h2>
          <p>发现能力、编排链路、执行任务、探查图谱，形成完整工程闭环。</p>
        </div>
        <div className="product-rail">
          {PRODUCT_CARDS.map(({ title, description, href, cta, Icon }) => (
            <Link key={title} href={localized(href)} className="product-card">
              <div className="product-card-top">
                <span className="product-icon">
                  <Icon size={18} strokeWidth={2} />
                </span>
                <h3>{title}</h3>
              </div>
              <p>{description}</p>
              <span className="link-arrow">
                {cta}
                <ArrowRight size={14} strokeWidth={2.1} />
              </span>
            </Link>
          ))}
        </div>
      </section>

      <section className="landing-container landing-section">
        <div className="section-heading">
          <h2>业务能力域矩阵</h2>
          <p>每个业务域由专属 Hub 编排器或独立标准化算子支撑，按需组合调用。</p>
        </div>
        <div className="capability-bento">
          {capabilityDomains.map((domain) => {
            const dotColor = DOMAIN_COLORS[domain.name] || "var(--accent)";
            return (
              <Link
                key={domain.name}
                href={localized(`/catalog?domain=${encodeURIComponent(domain.name)}`)}
                className="capability-card"
              >
                <div className="capability-card-top">
                  <span className="domain-dot" style={{ background: dotColor }} />
                  <h3>{domain.name}</h3>
                  <span className="capability-count tabular-nums">{domain.count} Skills</span>
                </div>
                <p>
                  {domain.hub
                    ? "由领域 Hub 统筹调度上下游分析与执行节点。"
                    : "标准化原子能力域，支持跨链路独立嵌入与组合调用。"}
                </p>
                <div className="capability-card-foot">
                  <span className="mono-id">{domain.hub || "standalone-domain"}</span>
                  <span className="link-arrow-sm">
                    查看域目录 <ArrowRight size={13} />
                  </span>
                </div>
              </Link>
            );
          })}
        </div>
      </section>

      <section className="landing-container landing-section">
        <div className="final-cta">
          <div>
            <h2>把下一次业务判断，交给一条可复查的 Skill 链路</h2>
            <p>从上传数据到生成报告，将分散的 Agent 提示词沉淀为可验证、可治理的工程资产。</p>
          </div>
          <div className="section-actions">
            <Link href={localized("/run")} className="btn-primary">
              运行工作流
            </Link>
            <Link href={localized("/graph")} className="btn-secondary">
              查看知识图谱
            </Link>
          </div>
        </div>
      </section>
    </div>
  );
}
