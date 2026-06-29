"use client";
import { useState, useEffect, useCallback, Suspense } from "react";
import { useRouter, useSearchParams } from "next/navigation";
import Link from "next/link";
import { api } from "@/lib/api";
import { Skill } from "@/lib/types";
import { useDebounce } from "@/lib/hooks";
import { DOMAIN_COLORS, COMPLEXITY_LABELS, TECH_TYPE_LABELS } from "@/lib/constants";

function CatalogContent() {
  const searchParams = useSearchParams();
  const router = useRouter();

  const [skills, setSkills] = useState<Skill[]>([]);
  const [hubs, setHubs] = useState<Skill[]>([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState(searchParams.get("search") || "");
  const debouncedSearch = useDebounce(search, 300);
  const [domain, setDomain] = useState(searchParams.get("domain") || "");
  const [techType, setTechType] = useState("");
  const [complexity, setComplexity] = useState("");
  const [meta, setMeta] = useState({ total: 0, page: 1, page_size: 20 });

  const load = useCallback(async () => {
    setLoading(true);
    try {
      const [sResp, h] = await Promise.all([
        api.getSkills({ search: debouncedSearch || undefined, domain: domain || undefined, tech_type: techType || undefined, complexity: complexity || undefined }),
        api.getHubs(),
      ]);
      setSkills(sResp.data);
      setHubs(h.data);
      setMeta(sResp.meta || { total: sResp.data.length, page: 1, page_size: 20 });
    } catch (e) { console.error(e); }
    finally { setLoading(false); }
  }, [debouncedSearch, domain, techType, complexity]);

  useEffect(() => { load(); }, [load]);

  const clearFilters = () => { setSearch(""); setDomain(""); setTechType(""); setComplexity(""); };

  const iconColor = (d: string, t: string) => {
    if (t === "Orchestrator") return "#7C3AED";
    return DOMAIN_COLORS[d] || "#64748B";
  };

  return (
    <>
      <div className="page-header">
        <h1>星链广场</h1>
        <p className="lead">81 个生产级 Agent Skill，按业务域、技术类型、复杂度可搜索筛选。每个 Skill 都是可执行的业务能力单元。</p>
      </div>

      {/* Filters */}
      <div className="filter-bar">
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="搜索 Skill 名称 / 描述 / 触发词..."
        />
        {["", "跨境电商", "知识工程", "Skill管理", "开发工具", "文档处理", "数据分析", "数据洞察"].map((d) => (
          <button key={d || "all-domain"} className={`filter-pill ${domain === d ? "active" : ""}`} onClick={() => setDomain(d)}>
            {d || "全部域"}
          </button>
        ))}
        <span style={{ color: "var(--line)", margin: "0 4px" }}>|</span>
        {["", "Orchestrator", "Analyzer", "Marketing", "DataAnalytics", "BusinessAnalytics", "MarketResearch", "ProductPlanning", "SalesOperations", "SEOOptimization"].map((t) => (
          <button key={t || "all-tech"} className={`filter-pill ${techType === t ? "active" : ""}`} onClick={() => setTechType(t)} style={{ fontSize: 11 }}>
            {t ? (TECH_TYPE_LABELS[t] || t) : "全部类型"}
          </button>
        ))}
        <span style={{ color: "var(--line)", margin: "0 4px" }}>|</span>
        {["", "minimal", "standard", "complex"].map((c) => (
          <button key={c || "all-comp"} className={`filter-pill ${complexity === c ? "active" : ""}`} onClick={() => setComplexity(c)}>
            {c ? COMPLEXITY_LABELS[c] || c : "全部复杂度"}
          </button>
        ))}
        {(search || domain || techType || complexity) && (
          <button onClick={clearFilters} style={{ fontSize: 12, color: "var(--accent)", background: "none", border: "none", cursor: "pointer", marginLeft: "auto" }}>
            清除筛选 ({meta.total})
          </button>
        )}
      </div>

      {/* Hub Section */}
      {!domain && !techType && !search && hubs.length > 0 && (
        <>
          <h3 style={{ fontSize: 16, fontWeight: 800, margin: "20px 0 12px", color: "var(--accent)" }}>Hub 编排器</h3>
          <div className="hub-grid">
            {hubs.map((hub) => (
              <Link key={hub.name} href={`/catalog/${hub.name}`} className="hub-card">
                <h4>{hub.name}</h4>
                <p className="desc">{hub.quick_tip || hub.core_function}</p>
                <div className="stats">
                  {hub.related_skills && <span>管理 {hub.related_skills.length} 个子 Skill</span>}
                  <span className="tag">{hub.business_domain}</span>
                </div>
              </Link>
            ))}
          </div>
        </>
      )}

      {/* Skill Cards */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", margin: "16px 0 12px" }}>
        <h3 style={{ fontSize: 16, fontWeight: 800 }}>
          {domain || techType || search ? `筛选结果: ${meta.total} 个 Skill` : `全部 Skills (${meta.total})`}
        </h3>
      </div>

      {loading ? (
        <div className="skill-grid">
          {Array.from({ length: 9 }).map((_, i) => (
            <div key={i} className="skill-card">
              <div className="skeleton" style={{ width: 36, height: 36 }} />
              <div className="skeleton" style={{ width: "70%", height: 18 }} />
              <div className="skeleton" style={{ width: "100%", height: 28 }} />
              <div className="skeleton" style={{ width: "60%", height: 14 }} />
            </div>
          ))}
        </div>
      ) : skills.length === 0 ? (
        <div className="empty-state">
          <h3>未找到匹配的 Skill</h3>
          <p>试试其他关键词或筛选条件</p>
          <button onClick={clearFilters} className="btn-primary" style={{ marginTop: 12 }}>清除所有筛选</button>
        </div>
      ) : (
        <div className="skill-grid">
          {skills.map((skill) => (
            <Link key={skill.name} href={`/catalog/${skill.name}`} className="skill-card">
              <div className="skill-card-header">
                <div className="skill-card-icon" style={{ background: iconColor(skill.business_domain, skill.tech_type) }}>
                  {skill.name.slice(0, 2).toUpperCase()}
                </div>
                <div>
                  <h4>{skill.name}</h4>
                  <div style={{ display: "flex", gap: 4, marginTop: 2 }}>
                    <span className="tag">{skill.business_domain}</span>
                    <span className="tag">{COMPLEXITY_LABELS[skill.complexity] || skill.complexity}</span>
                  </div>
                </div>
              </div>
              <p className="desc">{skill.quick_tip || skill.core_function || skill.description}</p>
              <div className="meta">
                <span>{skill.tech_type}</span>
                {skill.related_skills && skill.related_skills.length > 0 && (
                  <span>关联: {skill.related_skills.length} 个</span>
                )}
              </div>
              <div className="footer">
                <span style={{ fontSize: 11, color: "var(--muted)" }}>
                  {skill.compatibility ? Object.keys(skill.compatibility).filter(k => skill.compatibility[k] === "native").join(" · ") : ""}
                </span>
                <span style={{ fontSize: 12, fontWeight: 700, color: "var(--accent)" }}>详情 →</span>
              </div>
            </Link>
          ))}
        </div>
      )}
    </>
  );
}

export default function Catalog() {
  return (
    <Suspense fallback={<div className="empty-state"><h3>加载中...</h3></div>}>
      <CatalogContent />
    </Suspense>
  );
}
