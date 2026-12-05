"use client";
import { useState, useEffect, useCallback, Suspense } from "react";
import { useSearchParams } from "next/navigation";
import Link from "next/link";
import { ArrowRight, ChevronDown, SlidersHorizontal, Waypoints, X } from "lucide-react";
import { api } from "@/lib/api";
import { ScenarioData, Skill, TaxonomyData } from "@/lib/types";
import OrgTaxonomy from "@/components/catalog/org-taxonomy";
import XpertSkillDrawer from "@/components/catalog/xpert-skill-drawer";
import { useDebounce } from "@/lib/hooks";
import { DOMAIN_COLORS, COMPLEXITY_LABELS, TECH_TYPE_LABELS } from "@/lib/constants";
import { useLocale } from "next-intl";
import { withLocale } from "@/lib/locale-path";
import { compatibilitySummary } from "@/lib/skill-format";

const PAGE_SIZE = 24;
const DOMAIN_FILTERS = ["", "跨境电商", "知识工程", "Skill管理", "开发工具", "文档处理", "数据分析", "数据洞察"];
const TECH_TYPE_FILTERS = ["", "Orchestrator", "Analyzer", "Marketing", "DataAnalytics", "BusinessAnalytics", "MarketResearch", "ProductPlanning", "SalesOperations", "SEOOptimization"];
const COMPLEXITY_FILTERS = ["", "minimal", "standard", "complex"];

function parsePage(value: string | null): number {
  const parsed = Number(value);
  return Number.isFinite(parsed) && parsed > 0 ? Math.floor(parsed) : 1;
}

function CatalogContent() {
  const locale = useLocale();
  const searchParams = useSearchParams();

  const [skills, setSkills] = useState<Skill[]>([]);
  const [hubs, setHubs] = useState<Skill[]>([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState(searchParams.get("search") || "");
  const debouncedSearch = useDebounce(search, 300);
  const [domain, setDomain] = useState(searchParams.get("domain") || "");
  const [techType, setTechType] = useState("");
  const [complexity, setComplexity] = useState("");
  const [page, setPage] = useState(parsePage(searchParams.get("page")));
  const [meta, setMeta] = useState({ total: 0, page: 1, page_size: PAGE_SIZE });
  const [filtersOpen, setFiltersOpen] = useState(false);

  const load = useCallback(async () => {
    setLoading(true);
    try {
      const [sResp, h] = await Promise.all([
        api.getSkills({
          search: debouncedSearch || undefined,
          domain: domain || undefined,
          tech_type: techType || undefined,
          complexity: complexity || undefined,
          page,
          page_size: PAGE_SIZE,
        }),
        api.getHubs(),
      ]);
      const nextMeta = sResp.meta || { total: sResp.data.length, page, page_size: PAGE_SIZE };
      const nextTotalPages = Math.max(1, Math.ceil(nextMeta.total / PAGE_SIZE));
      if (nextMeta.total > 0 && page > nextTotalPages) {
        setPage(nextTotalPages);
        return;
      }
      setSkills(sResp.data);
      setHubs(h.data);
      setMeta(nextMeta);
    } catch (e) {
      console.error(e);
    } finally {
      setLoading(false);
    }
  }, [debouncedSearch, domain, techType, complexity, page]);

  useEffect(() => {
    load();
  }, [load]);

  const [scenarios, setScenarios] = useState<ScenarioData | null>(null);
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);
  const [xpertTid, setXpertTid] = useState<string | null>(null);
  useEffect(() => {
    api.getScenarios().then(setScenarios).catch(() => setScenarios(null));
    api.getTaxonomy().then(setTaxonomy).catch(() => setTaxonomy(null));
  }, []);

  const clearFilters = () => {
    setSearch("");
    setDomain("");
    setTechType("");
    setComplexity("");
    setPage(1);
  };

  const updatePage = (nextPage: number) => {
    const totalPages = Math.max(1, Math.ceil(meta.total / PAGE_SIZE));
    const boundedPage = Math.min(Math.max(nextPage, 1), totalPages);
    setPage(boundedPage);
    if (typeof window !== "undefined") {
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
  };

  const totalPages = Math.max(1, Math.ceil(meta.total / PAGE_SIZE));
  const currentStart = meta.total === 0 ? 0 : (page - 1) * PAGE_SIZE + 1;
  const currentEnd = meta.total === 0 ? 0 : Math.min((page - 1) * PAGE_SIZE + skills.length, meta.total);
  const visiblePages = Array.from({ length: totalPages }, (_, index) => index + 1);
  const activeFilterCount = [domain, techType, complexity].filter(Boolean).length + (search ? 1 : 0);
  const filterSummary = [
    search ? `关键词: ${search}` : "",
    domain ? `领域: ${domain}` : "",
    techType ? `类型: ${TECH_TYPE_LABELS[techType] || techType}` : "",
    complexity ? `复杂度: ${COMPLEXITY_LABELS[complexity] || complexity}` : "",
  ].filter(Boolean);

  const domainDotColor = (d: string) => DOMAIN_COLORS[d] || "var(--accent)";
  const localized = (href: string) => withLocale(locale, href);

  return (
    <>
      <div className="page-header">
        <h1>业务场景</h1>
        <p className="lead">
          按业务域、技术类型与复杂度检索生产级 Agent Skill，查阅每个能力的触发条件与输入输出契约。
        </p>
      </div>

      {taxonomy && taxonomy.meta?.counts?.experts ? (
        <OrgTaxonomy taxonomy={taxonomy} />
      ) : null}

      {scenarios && scenarios.total > 0 && (
        <section className="sc-panel">
          <div className="sc-head">
            <h2>垂直领域分类</h2>
            <span className="sc-summary">
              {Object.entries(scenarios.tree).map(([ind, node]) => `${ind} ${node.count} 题`).join(" · ")}
              {" · "}共 {scenarios.total} 个业务场景
            </span>
          </div>
          {Object.entries(scenarios.tree).map(([industry, indNode]) => (
            <details key={industry} className="sc-l1" open>
              <summary>
                <span className="sc-name">{industry}</span>
                <span className="sc-count tabular-nums">{indNode.count}</span>
                <span className="sc-meta">{Object.keys(indNode.s2).length} 个二级分类</span>
              </summary>
              <div className="sc-l2-wrap">
                {Object.entries(indNode.s2).map(([s2Name, s2Node]) => (
                  <details key={s2Name} className="sc-l2">
                    <summary>
                      <span className="sc-name">{s2Name}</span>
                      <span className="sc-count tabular-nums">{s2Node.count}</span>
                    </summary>
                    <ul className="sc-l3-list">
                      {Object.entries(s2Node.s3).map(([s3Name, s3Node]) => (
                        <li key={s3Name} className="sc-l3">
                          <span className="sc-name" title={s3Node.tids.join(", ")}>{s3Name}</span>
                          <span className="sc-tids">
                            {s3Node.tids.map((tid) => (
                              <button
                                key={tid}
                                type="button"
                                className="sc-tid"
                                title={`tid ${tid}`}
                                onClick={() => setXpertTid(tid)}
                              >
                                {tid.slice(-6)}
                              </button>
                            ))}
                          </span>
                          <span className="sc-count tabular-nums">{s3Node.count}</span>
                        </li>
                      ))}
                    </ul>
                  </details>
                ))}
              </div>
            </details>
          ))}
        </section>
      )}

      <div className="catalog-filter-shell">
        <div className="catalog-filter-main">
          <input
            value={search}
            onChange={(e) => {
              setSearch(e.target.value);
              setPage(1);
            }}
            placeholder="搜索 Skill 名称 / 描述 / 触发词..."
            aria-label="搜索 Skill"
          />
          <button
            type="button"
            className="filter-toggle"
            aria-expanded={filtersOpen}
            onClick={() => setFiltersOpen((open) => !open)}
          >
            <SlidersHorizontal size={15} />
            筛选
            {activeFilterCount > 0 && <span className="filter-count tabular-nums">{activeFilterCount}</span>}
            <ChevronDown size={14} className={filtersOpen ? "filter-chevron open" : "filter-chevron"} />
          </button>
          {activeFilterCount > 0 && (
            <button type="button" onClick={clearFilters} className="filter-clear">
              <X size={14} />清除
            </button>
          )}
        </div>
        <div className="catalog-filter-summary">
          {filterSummary.length > 0 ? filterSummary.join(" · ") : "显示全部生产级 Skill，可展开多维筛选面板按域或类型收窄。"}
          <span className="tabular-nums">共 {meta.total} 个结果</span>
        </div>
        {filtersOpen && (
          <div className="catalog-filter-panel">
            <div className="filter-group">
              <div className="filter-group-title">业务域</div>
              <div className="filter-pill-row">
                {DOMAIN_FILTERS.map((d) => (
                  <button
                    key={d || "all-domain"}
                    type="button"
                    className={`filter-pill ${domain === d ? "active" : ""}`}
                    onClick={() => {
                      setDomain(d);
                      setPage(1);
                    }}
                  >
                    {d || "全部域"}
                  </button>
                ))}
              </div>
            </div>
            <div className="filter-group">
              <div className="filter-group-title">技术类型</div>
              <div className="filter-pill-row">
                {TECH_TYPE_FILTERS.map((t) => (
                  <button
                    key={t || "all-tech"}
                    type="button"
                    className={`filter-pill ${techType === t ? "active" : ""}`}
                    onClick={() => {
                      setTechType(t);
                      setPage(1);
                    }}
                  >
                    {t ? TECH_TYPE_LABELS[t] || t : "全部类型"}
                  </button>
                ))}
              </div>
            </div>
            <div className="filter-group">
              <div className="filter-group-title">复杂度</div>
              <div className="filter-pill-row">
                {COMPLEXITY_FILTERS.map((c) => (
                  <button
                    key={c || "all-comp"}
                    type="button"
                    className={`filter-pill ${complexity === c ? "active" : ""}`}
                    onClick={() => {
                      setComplexity(c);
                      setPage(1);
                    }}
                  >
                    {c ? COMPLEXITY_LABELS[c] || c : "全部复杂度"}
                  </button>
                ))}
              </div>
            </div>
          </div>
        )}
      </div>

      {!domain && !techType && !search && hubs.length > 0 && (
        <section className="hub-section">
          <div className="section-title-row">
            <h2>
              <Waypoints size={15} />
              Hub 领域编排器
            </h2>
            <span>负责拆解复杂目标并调度下游子 Skill</span>
          </div>
          <div className="hub-grid">
            {hubs.map((hub) => (
              <Link key={hub.name} href={localized(`/catalog/${hub.name}`)} className="hub-card">
                <div className="hub-card-top">
                  <span className="mono-id">{hub.name}</span>
                  <span className="tag">{hub.business_domain}</span>
                </div>
                <p className="desc">{hub.quick_tip || hub.core_function}</p>
                <div className="hub-card-foot">
                  <span className="tabular-nums">
                    编排 {hub.related_skills ? hub.related_skills.length : 0} 个关联节点
                  </span>
                  <ArrowRight size={13} />
                </div>
              </Link>
            ))}
          </div>
        </section>
      )}

      <div className="catalog-section-bar">
        <h2>
          {domain || techType || search ? `筛选结果 (${meta.total})` : `全部生产级 Skills (${meta.total})`}
        </h2>
        <span className="tabular-nums">
          显示 {currentStart}–{currentEnd} · 第 {page}/{totalPages} 页
        </span>
      </div>

      {loading ? (
        <div className="skill-grid">
          {Array.from({ length: 9 }).map((_, i) => (
            <div key={i} className="skill-card">
              <div className="skeleton" style={{ width: "45%", height: 14 }} />
              <div className="skeleton" style={{ width: "75%", height: 18 }} />
              <div className="skeleton" style={{ width: "100%", height: 32 }} />
              <div className="skeleton" style={{ width: "60%", height: 14 }} />
            </div>
          ))}
        </div>
      ) : skills.length === 0 ? (
        <div className="empty-state">
          <h2>未找到匹配的 Skill</h2>
          <p>请尝试调整关键词或清除筛选条件。</p>
          <div className="error-state-actions">
            <button onClick={clearFilters} className="btn-primary" type="button">
              清除所有筛选
            </button>
          </div>
        </div>
      ) : (
        <div className="skill-grid">
          {skills.map((skill) => (
            <Link key={skill.name} href={localized(`/catalog/${skill.name}`)} className="skill-card">
              <div className="skill-card-meta-top">
                <span className="skill-domain-indicator">
                  <span className="domain-dot" style={{ background: domainDotColor(skill.business_domain) }} />
                  {skill.business_domain}
                </span>
                <span className="tag">{COMPLEXITY_LABELS[skill.complexity] || skill.complexity}</span>
              </div>
              <h3 className="mono-id">{skill.name}</h3>
              <p className="desc">{skill.quick_tip || skill.core_function || skill.description}</p>
              <div className="footer">
                <span className="skill-foot-meta">
                  {TECH_TYPE_LABELS[skill.tech_type] || skill.tech_type} · {compatibilitySummary(skill.compatibility)}
                </span>
                <span className="link-arrow-sm">
                  详情 <ArrowRight size={13} />
                </span>
              </div>
            </Link>
          ))}
        </div>
      )}

      {!loading && meta.total > PAGE_SIZE && (
        <nav className="pagination" aria-label="Skill 分页">
          <button type="button" className="page-button" onClick={() => updatePage(page - 1)} disabled={page === 1}>
            上一页
          </button>
          {visiblePages.map((pageNumber) => (
            <button
              key={pageNumber}
              type="button"
              className={`page-button tabular-nums ${pageNumber === page ? "active" : ""}`}
              onClick={() => updatePage(pageNumber)}
              aria-current={pageNumber === page ? "page" : undefined}
            >
              {pageNumber}
            </button>
          ))}
          <button type="button" className="page-button" onClick={() => updatePage(page + 1)} disabled={page === totalPages}>
            下一页
          </button>
        </nav>
      )}

      {xpertTid && <XpertSkillDrawer tid={xpertTid} onClose={() => setXpertTid(null)} />}
    </>
  );
}

export default function Catalog() {
  return (
    <Suspense fallback={<div className="empty-state"><h2>加载中...</h2></div>}>
      <CatalogContent />
    </Suspense>
  );
}
