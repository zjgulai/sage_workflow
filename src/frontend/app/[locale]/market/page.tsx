"use client";

import { useState, useEffect, useCallback, Suspense } from "react";
import { useSearchParams } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import {
  ArrowUpRight,
  BadgeCheck,
  Check,
  Copy,
  Download,
  Eye,
  FileCheck2,
  FileCode2,
  PackageCheck,
  Plug,
  ShieldAlert,
  ShieldCheck,
  Sparkles,
  Users,
  X,
} from "lucide-react";
import { api } from "@/lib/api";
import { MarketCatalogResponse, MarketSkillDetail, MarketSkillItem } from "@/lib/types";
import { DOMAIN_COLORS, COMPLEXITY_LABELS } from "@/lib/constants";
import { useDebounce } from "@/lib/hooks";
import { withLocale } from "@/lib/locale-path";

type DrawerTab = "overview" | "markdown" | "bundle";

function MarketStorefrontContent() {
  const locale = useLocale();
  const searchParams = useSearchParams();
  const isEn = locale === "en";
  const localized = (href: string) => withLocale(locale, href);

  const [items, setItems] = useState<MarketSkillItem[]>([]);
  const [categories, setCategories] = useState<string[]>([]);
  const [sourceUrl, setSourceUrl] = useState("");
  const [catalogSha, setCatalogSha] = useState("");
  const [total, setTotal] = useState(0);
  const [governance, setGovernance] = useState<MarketCatalogResponse["meta"]["governance"] | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const [search, setSearch] = useState(searchParams.get("search") || "");
  const debouncedSearch = useDebounce(search, 250);
  const [category, setCategory] = useState("全部");
  const [trust, setTrust] = useState("");
  const [sort, setSort] = useState("relevance");
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const [activeId, setActiveId] = useState<string | null>(null);
  const [detail, setDetail] = useState<MarketSkillDetail | null>(null);
  const [detailLoading, setDetailLoading] = useState(false);
  const [drawerTab, setDrawerTab] = useState<DrawerTab>("overview");

  const copyText = useCallback(async (key: string, value: string) => {
    try {
      await navigator.clipboard.writeText(value);
      setCopiedKey(key);
      setTimeout(() => setCopiedKey((cur) => (cur === key ? null : cur)), 2000);
    } catch {
      setCopiedKey(null);
    }
  }, []);

  const loadMarket = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const resp = await api.getMarketSkills({
        search: debouncedSearch || undefined,
        category: category !== "全部" ? category : undefined,
        trust: trust || undefined,
        sort,
        page_size: 200,
      });
      setItems(resp.data || []);
      setCategories(resp.categories || []);
      setSourceUrl(resp.source_url || api.sanbaoMarketSourceUrl());
      setCatalogSha(resp.catalog_sha256 || "");
      setTotal(resp.meta?.total ?? (resp.data?.length || 0));
      setGovernance(resp.meta?.governance || null);
    } catch (e) {
      setError(e instanceof Error ? e.message : "Failed to load market catalog");
    } finally {
      setLoading(false);
    }
  }, [debouncedSearch, category, trust, sort]);

  useEffect(() => {
    loadMarket();
  }, [loadMarket]);

  const openInspector = useCallback(async (skillId: string) => {
    setActiveId(skillId);
    setDrawerTab("overview");
    setDetail(null);
    setDetailLoading(true);
    try {
      const resp = await api.getMarketSkillDetail(skillId);
      setDetail(resp.data);
    } catch {
      setDetail(null);
    } finally {
      setDetailLoading(false);
    }
  }, []);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") setActiveId(null);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

  const effectiveSourceUrl = sourceUrl || api.sanbaoMarketSourceUrl();

  return (
    <div>
      <div className="page-header">
        <h1>{isEn ? "Sanbao Official Skill Market" : "Sanbao 官方技能市场"}</h1>
        <p className="lead">
          {isEn
            ? "Compiled, brand-clean Agent Skills compliant with Sanbao Market V2 (generic-skill-catalog-v1) and <=16-file UTF-8 bundle limits."
            : "面向 Sanbao 桌面端（generic-skill-catalog-v1）构建的受控技能分发源：全部通过 60K 自包含编译、<=16 文件纯 UTF-8 打包与品牌清零校验。"}
        </p>
      </div>

      <section className="sb-source-banner" aria-label="Sanbao 市场源接入">
        <div>
          <h2>
            <Sparkles size={16} />
            {isEn ? "Connect to Sanbao Desktop in 10 Seconds" : "一键接入 Sanbao 桌面端扩展市场"}
          </h2>
          <p>
            {isEn
              ? "Add this HTTPS feed in Sanbao Extensions > Skills > Sources to browse, preview, and install all verified skills without restarting."
              : "在 Sanbao 桌面端添加下方 HTTPS 目录源，即可在「扩展 › 技能」内实时检索、两阶段预检确认并免重启安装全部官方技能。"}
          </p>
          <div className="sb-source-steps">
            <span className="sb-source-step">01 · {isEn ? "Open Sanbao > Extensions > Skills" : "打开 Sanbao › 扩展 › 技能"}</span>
            <span className="sb-source-step">02 · {isEn ? "Switch to Sources tab > Add HTTPS Source" : "切至「来源」页签 › 添加自定义 HTTPS 源"}</span>
            <span className="sb-source-step">03 · {isEn ? "Preview & Confirm Install" : "预检确认后写入运行时技能根"}</span>
          </div>
        </div>

        <div className="sb-source-url-box">
          <div className="sb-source-url-row">
            <code className="sb-source-url-code" title={effectiveSourceUrl}>
              {effectiveSourceUrl}
            </code>
            <button
              type="button"
              className="sb-copy-btn"
              onClick={() => copyText("source", effectiveSourceUrl)}
            >
              {copiedKey === "source" ? <Check size={13} /> : <Copy size={13} />}
              {copiedKey === "source" ? (isEn ? "Copied" : "已复制") : (isEn ? "Copy Source URL" : "复制市场源")}
            </button>
          </div>
          <div className="sb-source-meta tabular-nums">
            <span>协议: generic-skill-catalog-v1</span>
            <span>可安装: {total} Skills (100%)</span>
            {governance && (
              <span>
                S5 强契约: {governance.typed_contracts}/{governance.executable_total} ({governance.typed_contract_pct}%)
              </span>
            )}
            {governance && (
              <span>
                实证徽章: {governance.eval_badges}/{governance.executable_total} ({governance.eval_badge_pct}%)
              </span>
            )}
            {catalogSha && <span>指纹: {catalogSha.slice(0, 12)}</span>}
          </div>
        </div>
      </section>

      <div className="catalog-filter-shell">
        <div className="catalog-filter-main">
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder={
              isEn
                ? "BM25 search by skill ID, scenario, trigger phrase, or expert..."
                : "BM25 搜索技能名称 / 场景诉求 / 触发词（如：母婴选品、PPC广告优化、退货分析）..."
            }
            aria-label="搜索市场技能"
          />
          <select
            className="sb-select"
            value={trust}
            onChange={(e) => setTrust(e.target.value)}
            aria-label="信任等级筛选"
          >
            <option value="">{isEn ? "All Trust Tiers" : "全部信任级别"}</option>
            <option value="official">{isEn ? "Official Policy-Enforced" : "官方强策略受控 (Official)"}</option>
            <option value="verified">{isEn ? "Verified Schema" : "标准结构核验 (Verified)"}</option>
          </select>
          <select
            className="sb-select"
            value={sort}
            onChange={(e) => setSort(e.target.value)}
            aria-label="排序方式"
          >
            <option value="relevance">{isEn ? "Sort: Recommended" : "排序：综合推荐"}</option>
            <option value="routing">{isEn ? "Sort: Routing Hit@1" : "排序：路由命中率"}</option>
            <option value="bundle_size">{isEn ? "Sort: Compact Size" : "排序：轻量优先"}</option>
            <option value="name">{isEn ? "Sort: Name A-Z" : "排序：标识符 A-Z"}</option>
          </select>
        </div>

        {categories.length > 0 && (
          <div className="filter-pill-row" style={{ marginTop: 12 }}>
            {["全部", ...categories].map((cat) => (
              <button
                key={cat}
                type="button"
                className={`filter-pill ${category === cat ? "active" : ""}`}
                onClick={() => setCategory(cat)}
              >
                {cat === "全部" ? (isEn ? "All Categories" : "全部分类") : cat}
              </button>
            ))}
          </div>
        )}

        <div className="catalog-filter-summary">
          <span>
            {isEn
              ? "Every package enforces SKILL.md <= 60K chars, <= 16 UTF-8 files, and zero legacy host coupling."
              : "全部条目均已内联关键参考摘要（单文件 SKILL.md <= 60K 字符），离线包剥离测试与二进制噪声（<= 16 个 UTF-8 文件）。"}
          </span>
          <span className="tabular-nums">
            {isEn ? `${total} installable skills` : `共 ${total} 个可安装技能`}
          </span>
        </div>
      </div>

      {error ? (
        <div className="empty-state">
          <h2>{isEn ? "Market Feed Unavailable" : "市场目录加载失败"}</h2>
          <p>{error}</p>
        </div>
      ) : loading ? (
        <div className="skill-grid">
          {[1, 2, 3, 4, 5, 6].map((i) => (
            <div key={i} className="skeleton" style={{ height: 196 }} />
          ))}
        </div>
      ) : items.length === 0 ? (
        <div className="empty-state">
          <h2>{isEn ? "No Matching Skills" : "未找到匹配的市场技能"}</h2>
          <p>{isEn ? "Try another keyword or clear category filters." : "请尝试调整搜索词或切换全部分类。"}</p>
          <div className="error-state-actions">
            <button
              type="button"
              className="btn-primary"
              onClick={() => {
                setSearch("");
                setCategory("全部");
                setTrust("");
              }}
            >
              {isEn ? "Reset Filters" : "重置筛选条件"}
            </button>
          </div>
        </div>
      ) : (
        <div className="skill-grid">
          {items.map((item) => {
            const dotColor = DOMAIN_COLORS[item.business_domain] || "var(--accent)";
            return (
              <article key={item.id} className="skill-card market-skill-card">
                <div className="skill-card-meta-top">
                  <span className="skill-domain-indicator">
                    <span className="domain-dot" style={{ background: dotColor }} />
                    {item.category}
                  </span>
                  <span className={`sb-trust-pill ${item.trust}`}>
                    {item.trust === "official" ? <ShieldCheck size={11} /> : <PackageCheck size={11} />}
                    {item.trust === "official"
                      ? isEn
                        ? "Official"
                        : "强契约受控"
                      : isEn
                      ? "Verified"
                      : "已核验"}
                  </span>
                </div>

                <h3 className="sb-card-title-zh">{item.displayName}</h3>
                <div className="sb-card-slug">{item.id} · v{item.version}</div>
                <p className="desc">{item.summary}</p>

                {item.recommended_experts.length > 0 && (
                  <div className="sb-expert-row" aria-label={isEn ? "Recommended experts" : "推荐专家"}>
                    <span className="sb-row-label">
                      <Users size={11} />
                      {isEn ? "Recommended" : "推荐"}
                    </span>
                    {item.recommended_experts.slice(0, 3).map((expertId) => {
                      const exp = item.experts.find((candidate) => candidate.id === expertId);
                      return (
                        <Link
                          key={expertId}
                          href={localized("/catalog/org")}
                          className="sb-expert-chip"
                          title={`${expertId} · ${exp?.title || (isEn ? "Recommended expert" : "推荐专家")}`}
                        >
                          {exp?.alias || expertId} ({expertId})
                        </Link>
                      );
                    })}
                    {item.recommended_experts.length > 3 && (
                      <span className="sb-expert-chip">+{item.recommended_experts.length - 3}</span>
                    )}
                  </div>
                )}

                {item.required_connectors.length > 0 && (
                  <div className="sb-protocol-row" aria-label={isEn ? "Required connectors" : "连接器依赖"}>
                    <span className="sb-row-label">
                      <Plug size={11} />
                      {isEn ? "Connectors" : "连接器"}
                    </span>
                    {item.required_connectors.slice(0, 3).map((connector) => (
                      <span key={connector} className="sb-protocol-chip connector">
                        {connector}
                      </span>
                    ))}
                    {item.required_connectors.length > 3 && (
                      <span className="sb-protocol-chip connector">+{item.required_connectors.length - 3}</span>
                    )}
                  </div>
                )}

                <div className="sb-protocol-row sb-eval-row">
                  <span className="sb-protocol-chip eval">
                    <BadgeCheck size={11} />
                    L{item.eval_badge.level} · {item.eval_badge.layers.length > 0 ? item.eval_badge.layers.join(" + ") : isEn ? "unverified" : "未验证"}
                  </span>
                  {item.eval_badge.routing_hit1 != null && (
                    <span className="sb-protocol-chip muted">Hit@1 {(item.eval_badge.routing_hit1 * 100).toFixed(0)}%</span>
                  )}
                  <span className={`sb-protocol-chip ${item.typed_contract ? "ok" : "warn"}`}>
                    <FileCheck2 size={11} />
                    {item.typed_contract ? (isEn ? "typed" : "强契约") : (isEn ? "contract pending" : "契约待补")}
                  </span>
                  <span className={`sb-protocol-chip ${item.policy_classified ? "ok" : "warn"}`}>
                    <ShieldAlert size={11} />
                    {item.policy_classified ? (isEn ? `policy ${item.risk_level}` : `策略 ${item.risk_level}`) : (isEn ? "policy pending" : "策略待分类")}
                  </span>
                </div>

                <div className="market-meta-row tabular-nums">
                  <span>{COMPLEXITY_LABELS[item.complexity] || item.complexity}</span>
                  <span>{item.bundle_file_count}/16 文件</span>
                  <span>{(item.compiled_md_chars / 1000).toFixed(1)}K chars</span>
                </div>

                <div className="footer">
                  <button
                    type="button"
                    className="btn-secondary btn-sm"
                    onClick={() => openInspector(item.id)}
                  >
                    <Eye size={13} />
                    {isEn ? "Inspect SKILL.md" : "预检与源码"}
                  </button>
                  <div className="sb-card-actions">
                    <a
                      href={api.marketSkillBundleUrl(item.id)}
                      download
                      className="btn-primary btn-sm"
                      title="下载符合 Sanbao <=16 文件 UTF-8 规范的离线包"
                    >
                      <Download size={13} />
                      {isEn ? "Bundle" : "下载包"}
                    </a>
                  </div>
                </div>
              </article>
            );
          })}
        </div>
      )}

      {activeId && (
        <div className="xs-backdrop" onClick={() => setActiveId(null)}>
          <aside className="xs-drawer" onClick={(e) => e.stopPropagation()} aria-label="技能分发预检抽屉">
            <header className="xs-head">
              <div className="xs-head-main">
                <div className="xs-head-title">{detail?.displayName || activeId}</div>
                <div className="xs-head-sub">
                  <code>{activeId}</code>
                  {detail && <span>v{detail.version}</span>}
                  {detail?.sanbao_alias && detail.sanbao_alias !== activeId && (
                    <span className="xs-experts">Sanbao 映射: {detail.sanbao_alias}</span>
                  )}
                </div>
              </div>
              <div className="xs-head-actions">
                <a className="xs-download" href={api.marketSkillBundleUrl(activeId)} download>
                  <Download size={14} /> {isEn ? "Download .zip" : "下载合规包"}
                </a>
                <Link className="xs-download" href={localized(`/catalog/${activeId}`)}>
                  {isEn ? "Full Spec" : "详情页"} <ArrowUpRight size={13} />
                </Link>
                <button type="button" className="xs-close" onClick={() => setActiveId(null)} aria-label="关闭">
                  <X size={18} />
                </button>
              </div>
            </header>

            <nav className="xs-tabs">
              <button
                type="button"
                className={`xs-tab ${drawerTab === "overview" ? "active" : ""}`}
                onClick={() => setDrawerTab("overview")}
              >
                {isEn ? "Contract & Sanbao Gate" : "契约与准入门禁"}
              </button>
              <button
                type="button"
                className={`xs-tab ${drawerTab === "markdown" ? "active" : ""}`}
                onClick={() => setDrawerTab("markdown")}
              >
                <FileCode2 size={12} style={{ display: "inline", marginRight: 4 }} />
                {isEn ? "Compiled SKILL.md" : "编译后 SKILL.md"}
              </button>
              <button
                type="button"
                className={`xs-tab ${drawerTab === "bundle" ? "active" : ""}`}
                onClick={() => setDrawerTab("bundle")}
              >
                {isEn ? `Bundle Files (${detail?.bundle_file_count ?? "…"})` : `包内文件 (${detail?.bundle_file_count ?? "…"})`}
              </button>
            </nav>

            <div className="xs-body">
              {detailLoading && <div className="xs-loading">{isEn ? "Loading compiled artifact..." : "正在读取编译产物…"}</div>}
              {!detailLoading && detail && drawerTab === "overview" && (
                <div>
                  <div className="xs-install">
                    <ShieldCheck size={16} />
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div className="xs-install-title">Sanbao 单文件直装源地址（SKILL.md）</div>
                      <code className="xs-install-cmd">{detail.skillMdUrl}</code>
                      <div className="xs-install-hint" style={{ display: "flex", gap: 10, marginTop: 8 }}>
                        <button
                          type="button"
                          className="oe-mini"
                          onClick={() => copyText("md-url", detail.skillMdUrl)}
                        >
                          {copiedKey === "md-url" ? <Check size={12} /> : <Copy size={12} />}
                          {copiedKey === "md-url" ? "已复制链接" : "复制 SKILL.md 链接"}
                        </button>
                        <button
                          type="button"
                          className="oe-mini"
                          onClick={() => copyText("md-body", detail.compiled_skill_md)}
                        >
                          {copiedKey === "md-body" ? <Check size={12} /> : <Copy size={12} />}
                          {copiedKey === "md-body" ? "已复制全文" : "复制编译后全文"}
                        </button>
                      </div>
                    </div>
                  </div>

                  <div className="sb-io-box">
                    <strong>输入契约 (Input)</strong>
                    <span>{detail.input_summary || "标准业务上下文"}</span>
                  </div>
                  <div className="sb-io-box">
                    <strong>输出产物 (Output)</strong>
                    <span>{detail.output_summary || "结构化分析与决策建议"}</span>
                  </div>

                  <div className="sb-io-box">
                    <strong>{isEn ? "Market V2+ Protocol" : "Market V2+ 协议"}</strong>
                    <div className="sb-protocol-detail">
                      <div className="sb-protocol-line">
                        <span>{isEn ? "Connector dependencies" : "连接器依赖"}</span>
                        <div className="sb-protocol-values">
                          {detail.required_connectors.length > 0 ? (
                            detail.required_connectors.map((connector) => (
                              <span key={connector} className="sb-protocol-chip connector">
                                <Plug size={11} />
                                {connector}
                              </span>
                            ))
                          ) : (
                            <span className="sb-protocol-chip muted">{isEn ? "none" : "无外部依赖"}</span>
                          )}
                        </div>
                      </div>
                      <div className="sb-protocol-line">
                        <span>{isEn ? "Recommended experts" : "推荐专家"}</span>
                        <div className="sb-protocol-values">
                          {detail.recommended_experts.length > 0 ? (
                            detail.recommended_experts.map((expertId) => {
                              const exp = detail.experts.find((candidate) => candidate.id === expertId);
                              return (
                                <span key={expertId} className="sb-expert-chip" title={`${expertId} · ${exp?.title || ""}`}>
                                  {exp?.alias || expertId} ({expertId})
                                </span>
                              );
                            })
                          ) : (
                            <span className="sb-protocol-chip muted">{isEn ? "none" : "未声明"}</span>
                          )}
                        </div>
                      </div>
                      <div className="sb-protocol-line">
                        <span>{isEn ? "Evaluation badge" : "实证徽章"}</span>
                        <div className="sb-protocol-values">
                          <span className="sb-protocol-chip eval">
                            <BadgeCheck size={11} />
                            L{detail.eval_badge.level}
                          </span>
                          {detail.eval_badge.layers.map((layer) => (
                            <span key={layer} className="sb-protocol-chip muted">{layer}</span>
                          ))}
                          {detail.eval_badge.routing_hit1 != null && (
                            <span className="sb-protocol-chip muted">
                              routing_hit1 {(detail.eval_badge.routing_hit1 * 100).toFixed(1)}%
                            </span>
                          )}
                        </div>
                      </div>
                      <div className="sb-protocol-line">
                        <span>{isEn ? "Contract status" : "契约状态"}</span>
                        <div className="sb-protocol-values">
                          <span className={`sb-protocol-chip ${detail.typed_contract ? "ok" : "warn"}`}>
                            <FileCheck2 size={11} />
                            {detail.typed_contract ? "typed_contract" : isEn ? "typed_contract pending" : "typed_contract 待补"}
                          </span>
                          <span className={`sb-protocol-chip ${detail.policy_classified ? "ok" : "warn"}`}>
                            <ShieldAlert size={11} />
                            {detail.policy_classified ? `policy_classified · ${detail.risk_level}` : isEn ? "policy_classified pending" : "policy_classified 待分类"}
                          </span>
                        </div>
                      </div>
                    </div>
                  </div>

                  <dl className="xs-meta" style={{ marginTop: 14 }}>
                    <div className="xs-meta-row">
                      <dt>单文件体积</dt>
                      <dd className="tabular-nums">{detail.compiled_md_chars.toLocaleString()} / 60,000 chars</dd>
                    </div>
                    <div className="xs-meta-row">
                      <dt>离线包文件</dt>
                      <dd className="tabular-nums">{detail.bundle_file_count} / 16 UTF-8 files</dd>
                    </div>
                    <div className="xs-meta-row">
                      <dt>离线包总长</dt>
                      <dd className="tabular-nums">{detail.bundle_total_chars.toLocaleString()} / 262,144 chars</dd>
                    </div>
                    <div className="xs-meta-row">
                      <dt>脚本入口</dt>
                      <dd>{detail.entrypoint || "纯提示词编排（免执行权限）"}</dd>
                    </div>
                    <div className="xs-meta-row">
                      <dt>风险分级</dt>
                      <dd>{detail.risk_level}</dd>
                    </div>
                    <div className="xs-meta-row">
                      <dt>SHA-256</dt>
                      <dd className="mono-id">{detail.compiled_md_sha256.slice(0, 16)}…</dd>
                    </div>
                  </dl>

                  {detail.experts.length > 0 && (
                    <div className="ot-block">
                      <div className="ot-block-title">归属 Sanbao 数字员工 ({detail.experts.length})</div>
                      <div className="ot-chips">
                        {detail.experts.map((e) => (
                          <span key={e.id} className="ot-chip">
                            {e.alias} · {e.title} ({e.id})
                          </span>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {!detailLoading && detail && drawerTab === "markdown" && (
                <pre className="xs-pre">{detail.compiled_skill_md}</pre>
              )}

              {!detailLoading && detail && drawerTab === "bundle" && (
                <div className="xs-assets">
                  <p className="xs-desc">
                    以下文件列表已剥离 <code>tests/</code>、<code>eval-reports/</code>、<code>.skill-meta/</code> 与二进制附件，100% 通过 Sanbao <code>scanSkillBundleDir</code> 校验：
                  </p>
                  {detail.bundle_files.map((rel, idx) => (
                    <div key={rel} className="xs-asset-row">
                      <span className="mono-id">{rel}</span>
                      <span className="xs-asset-size tabular-nums">#{idx + 1}</span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </aside>
        </div>
      )}
    </div>
  );
}

export default function MarketPage() {
  return (
    <Suspense fallback={<div className="empty-state"><h2>加载市场目录…</h2></div>}>
      <MarketStorefrontContent />
    </Suspense>
  );
}
