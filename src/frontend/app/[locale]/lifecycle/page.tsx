"use client";

import { useEffect, useMemo, useState } from "react";
import Link from "next/link";
import { useRouter } from "next/navigation";
import { useLocale } from "next-intl";
import {
  Activity,
  ArrowRight,
  CheckCircle2,
  Flame,
  PackagePlus,
  RefreshCw,
  ShieldAlert,
  Upload,
  X,
} from "lucide-react";
import { api } from "@/lib/api";
import {
  AmbiguousItem,
  BatchPreviewData,
  BatchRunResultItem,
  BatchStatusData,
  LifecycleData,
  LifecycleItem,
  LifecycleStage,
  RefinerySubmission,
  RoutingBenchData,
  SanbaoQueueItem,
} from "@/lib/types";
import { COMPLEXITY_LABELS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";

type WorkbenchTab = "refinery" | "sanbao_queue" | "batch" | "catalog" | "telemetry_retro";

const STAGE_META: Record<LifecycleStage, { title: string; hint: string; color: string }> = {
  incubation: { title: "孵化中", hint: "under_review_skill/ · 试跑与迭代，未达晋升门槛", color: "var(--brass-gold)" },
  production: { title: "正式目录", hint: "skills/ · 通过评估，可被 Sanbao 市场编译分发", color: "var(--accent)" },
  archive: { title: "已归档", hint: "archive/ · 退役留底，不再路由", color: "var(--storm-gray)" },
};
const STAGE_ORDER: LifecycleStage[] = ["incubation", "production", "archive"];

export default function LifecyclePage() {
  const locale = useLocale();
  const router = useRouter();
  const localized = (href: string) => withLocale(locale, href);

  const [tab, setTab] = useState<WorkbenchTab>("refinery");
  const [data, setData] = useState<LifecycleData | null>(null);
  const [routing, setRouting] = useState<RoutingBenchData | null>(null);
  const [submissions, setSubmissions] = useState<RefinerySubmission[]>([]);
  const [queueItems, setQueueItems] = useState<SanbaoQueueItem[]>([]);
  const [queueCounts, setQueueCounts] = useState<Record<string, number>>({});
  const [queueFilter, setQueueFilter] = useState("");
  const [queueStatus, setQueueStatus] = useState("");

  const [telemetry, setTelemetry] = useState<Array<{ day: string; skill_id: string; version: string; preview_count: number; bundle_download_count: number }>>([]);
  const [retros, setRetros] = useState<Array<{ id: string; skill_name: string; phenomenon: string; root_cause: string; countermeasure: string; recurrence_count: number; status: string; linked_submission_id: string | null }>>([]);

  const [intakeOpen, setIntakeOpen] = useState(false);
  const [intakeMode, setIntakeMode] = useState<"paste" | "upload">("paste");
  const [targetName, setTargetName] = useState("");
  const [sourceUrl, setSourceUrl] = useState("");
  const [pasteMd, setPasteMd] = useState("");
  const [uploadFile, setUploadFile] = useState<File | null>(null);
  const [submitting, setSubmitting] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);

  const [retroSkill, setRetroSkill] = useState("");
  const [retroPhenom, setRetroPhenom] = useState("");
  const [depSkill, setDepSkill] = useState("");
  const [depResult, setDepResult] = useState<{ skill_name: string; safe_to_archive: boolean; active_reference_count: number; references: Array<{ source: string; consumer: string }> } | null>(null);

  const [batchPreview, setBatchPreview] = useState<BatchPreviewData | null>(null);
  const [batchStatus, setBatchStatus] = useState<BatchStatusData | null>(null);
  const [batchSource, setBatchSource] = useState("all");
  const [batchLimit, setBatchLimit] = useState(20);
  const [batchAccio, setBatchAccio] = useState(true);
  const [batchRunning, setBatchRunning] = useState(false);
  const [batchResults, setBatchResults] = useState<BatchRunResultItem[]>([]);
  const [batchOutcomes, setBatchOutcomes] = useState<Record<string, number>>({});
  const [promoting, setPromoting] = useState(false);
  const [promoteMsg, setPromoteMsg] = useState<string | null>(null);
  const [ambiguousItems, setAmbiguousItems] = useState<AmbiguousItem[]>([]);
  const [ambExpanded, setAmbExpanded] = useState<string | null>(null);
  const [ambBusy, setAmbBusy] = useState<string | null>(null);

  const reloadAll = async () => {
    const [lc, rt, rf, sq, tm] = await Promise.all([
      api.getLifecycle(),
      api.getLifecycleRouting().catch(() => null),
      api.getRefinerySubmissions().catch(() => ({ items: [], counts: {} })),
      api.getSanbaoPendingQueue({ status: queueStatus || undefined, q: queueFilter || undefined, limit: 80 }).catch(() => ({ items: [], counts: {}, total: 0 })),
      api.getRefineryTelemetry().catch(() => ({ telemetry: [], retros: [] })),
    ]);
    const [bp, bs, am] = await Promise.all([
      api.getBatchPreview("all").catch(() => null),
      api.getBatchStatus().catch(() => null),
      api.getAmbiguousRankings(100).catch(() => null),
    ]);
    setBatchPreview(bp);
    setBatchStatus(bs);
    setAmbiguousItems(am?.items || []);
    setData(lc);
    setRouting(rt);
    setSubmissions(rf.items || []);
    setQueueItems(sq.items || []);
    setQueueCounts(sq.counts || {});
    setTelemetry(tm.telemetry || []);
    setRetros(tm.retros || []);
  };

  useEffect(() => {
    reloadAll();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [queueFilter, queueStatus]);

  const grouped = useMemo(() => {
    const map: Record<LifecycleStage, LifecycleItem[]> = { incubation: [], production: [], archive: [] };
    (data?.items ?? []).forEach((item) => map[item.stage]?.push(item));
    return map;
  }, [data]);

  const handleIntakeSubmit = async () => {
    if (!targetName.trim()) {
      setNotice("请填写规范的 kebab-case Skill 名称");
      return;
    }
    setSubmitting(true);
    setNotice(null);
    try {
      const resp =
        intakeMode === "upload" && uploadFile
          ? await api.intakeUploadSkill(targetName.trim(), uploadFile)
          : await api.intakePasteSkill({
              target_skill_name: targetName.trim(),
              skill_md_content: pasteMd,
              source_url: sourceUrl.trim() || undefined,
            });
      setIntakeOpen(false);
      router.push(localized(`/lifecycle/${resp.data.id}`));
    } catch (e) {
      setNotice(e instanceof Error ? e.message : "导入失败（请确认已登录或内容格式合法）");
    } finally {
      setSubmitting(false);
    }
  };

  const handleImportSanbao = async (name: string) => {
    setNotice(null);
    try {
      const resp = await api.intakeFromSanbaoQueue(name);
      router.push(localized(`/lifecycle/${resp.data.id}`));
    } catch (e) {
      setNotice(e instanceof Error ? e.message : "拉入精炼失败（请确认已登录）");
    }
  };

  const handleAddRetro = async () => {
    if (!retroSkill.trim() || !retroPhenom.trim()) return;
    await api.createRetroEvent({ skill_name: retroSkill.trim(), phenomenon: retroPhenom.trim() });
    setRetroSkill("");
    setRetroPhenom("");
    reloadAll();
  };

  const handleSpawnFromRetro = async (retroId: string) => {
    const res = await api.spawnRefineryFromRetro(retroId);
    router.push(localized(`/lifecycle/${res.submission_id}`));
  };

  const handleCheckDeprecation = async () => {
    if (!depSkill.trim()) return;
    const res = await api.checkDeprecationImpact(depSkill.trim());
    setDepResult(res.data);
  };

  const handleRunBatch = async () => {
    setBatchRunning(true);
    setPromoteMsg(null);
    try {
      const resp = await api.runBatchImport({ source: batchSource, limit: batchLimit, download_accio: batchAccio, auto_advance: true });
      setBatchResults(resp.items || []);
      setBatchOutcomes(resp.outcomes || {});
      const bs = await api.getBatchStatus().catch(() => null);
      setBatchStatus(bs);
      const rf = await api.getRefinerySubmissions().catch(() => ({ items: [], counts: {} }));
      setSubmissions(rf.items || []);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : "批量导入失败");
    } finally {
      setBatchRunning(false);
    }
  };

  const handleBatchPromote = async () => {
    setPromoting(true);
    setPromoteMsg(null);
    try {
      const resp = await api.runBatchPromote(200);
      setPromoteMsg(`已晋升 ${resp.promoted_count} 个技能进入正式目录并完成全量同步编译`);
      reloadAll();
    } catch (e) {
      setPromoteMsg(e instanceof Error ? e.message : "批量晋升失败（六道门禁未全绿或同步失败）");
    } finally {
      setPromoting(false);
    }
  };

  const handleAmbVerdict = async (name: string, winnerIndex: number | null) => {
    setAmbBusy(name);
    try {
      await api.verdictAmbiguous(name, { winner_index: winnerIndex, auto_advance: true });
      setAmbiguousItems((prev) => prev.filter((it) => it.name !== name));
      const rf = await api.getRefinerySubmissions().catch(() => ({ items: [], counts: {} }));
      setSubmissions(rf.items || []);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : "择优裁决失败");
    } finally {
      setAmbBusy(null);
    }
  };

  return (
    <>
      <div className="page-header rf-header-row">
        <div>
          <h1>Skill 精炼与全生命周期工作台</h1>
          <p className="lead">
            外部 Skill 收编分诊 → 安全与六维体检 → 在线精炼与规则核销 → 81+1 路由沙盒 → Sanbao 市场受控发布（ADR-0004）。
          </p>
        </div>
        <button type="button" className="btn-primary" onClick={() => setIntakeOpen(true)}>
          <PackagePlus size={15} />导入外部 Skill
        </button>
      </div>

      {notice && <div className="market-notice error">{notice}</div>}

      {data && (
        <div className="lc-pipeline">
          <div className="lc-pipe-card" style={{ borderTopColor: "var(--accent)" }}>
            <strong className="tabular-nums">{submissions.length}</strong>
            <span>精炼中收编单</span>
          </div>
          {STAGE_ORDER.map((stage) => (
            <div key={stage} className="lc-pipe-step">
              <span className="lc-pipe-arrow">→</span>
              <div className="lc-pipe-card" style={{ borderTopColor: STAGE_META[stage].color }}>
                <strong className="tabular-nums">{data.counts[stage]}</strong>
                <span>{STAGE_META[stage].title}</span>
              </div>
            </div>
          ))}
          <div className="lc-pipe-step">
            <span className="lc-pipe-arrow">·</span>
            <div className="lc-pipe-card" style={{ borderTopColor: "#0D9488" }}>
              <strong className="tabular-nums">
                {routing?.hit_at_1 != null ? `${(routing.hit_at_1 * 100).toFixed(1)}%` : "—"}
              </strong>
              <span>全库路由 Hit@1</span>
            </div>
          </div>
        </div>
      )}

      <div className="report-section-tabs" style={{ marginBottom: 20 }}>
        <button type="button" className={tab === "refinery" ? "active" : ""} onClick={() => setTab("refinery")}>
          精炼流水线 ({submissions.length})
        </button>
        <button type="button" className={tab === "sanbao_queue" ? "active" : ""} onClick={() => setTab("sanbao_queue")}>
          Sanbao 待物化队列 ({(queueCounts.governed || 0) + (queueCounts.resolved || 0) + (queueCounts.ambiguous || 0)})
        </button>
        <button type="button" className={tab === "batch" ? "active" : ""} onClick={() => setTab("batch")}>
          批量精炼 · 歧义择优 ({batchPreview ? batchPreview.counts.total : "…"})
        </button>
        <button type="button" className={tab === "telemetry_retro" ? "active" : ""} onClick={() => setTab("telemetry_retro")}>
          拉取遥测 · 坑点回流 · 退役 ({retros.length})
        </button>
        <button type="button" className={tab === "catalog" ? "active" : ""} onClick={() => setTab("catalog")}>
          仓内目录状态 ({data ? data.counts.incubation + data.counts.production + data.counts.archive : "…"})
        </button>
      </div>

      {tab === "refinery" && (
        <section className="detail-section">
          <div className="section-title-row">
            <h2>外部 Skill 精炼收编单</h2>
            <span className="tag">沙盒状态机</span>
          </div>
          {submissions.length === 0 ? (
            <div className="empty-state">
              <h2>当前精炼沙盒为空</h2>
              <p>点击右上角「导入外部 Skill」上传 ZIP / 粘贴 SKILL.md，或从「Sanbao 待物化队列」一键拉入候选。</p>
            </div>
          ) : (
            <div className="data-table-wrap">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>目标 Skill ID</th>
                    <th>来源</th>
                    <th>分诊裁决</th>
                    <th>状态</th>
                    <th>六道门禁</th>
                    <th className="act-col">进入工坊</th>
                  </tr>
                </thead>
                <tbody>
                  {submissions.map((s) => {
                    const gPass = Object.values(s.gates_summary.gates || {}).filter((g) => g.status === "pass").length;
                    return (
                      <tr key={s.id}>
                        <td className="mono-id">{s.target_skill_name}</td>
                        <td>{s.intake_source_type}</td>
                        <td>{s.triage_decision}</td>
                        <td><span className="tag">{s.state}</span></td>
                        <td className="tabular-nums">{gPass} / 6 通过</td>
                        <td className="act-col">
                          <Link href={localized(`/lifecycle/${s.id}`)} className="link-arrow-sm">
                            打开工坊 <ArrowRight size={12} />
                          </Link>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {tab === "sanbao_queue" && (
        <section className="detail-section">
          <div className="oe-toolbar">
            <input
              className="run-text-input"
              style={{ maxWidth: 320 }}
              placeholder="搜索 Sanbao 待物化技能名 / 标题..."
              value={queueFilter}
              onChange={(e) => setQueueFilter(e.target.value)}
            />
            <select className="sb-select" value={queueStatus} onChange={(e) => setQueueStatus(e.target.value)}>
              <option value="">全部未入库状态</option>
              <option value="governed">governed ({queueCounts.governed || 0})</option>
              <option value="resolved">resolved ({queueCounts.resolved || 0})</option>
              <option value="ambiguous">ambiguous ({queueCounts.ambiguous || 0})</option>
              <option value="missing">missing ({queueCounts.missing || 0})</option>
            </select>
          </div>
          <div className="data-table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Sanbao Name</th>
                  <th>标题</th>
                  <th>分类</th>
                  <th>对齐状态</th>
                  <th className="act-col">操作</th>
                </tr>
              </thead>
              <tbody>
                {queueItems.map((item) => (
                  <tr key={item.name}>
                    <td className="mono-id">{item.name}</td>
                    <td>{item.title}</td>
                    <td>{item.category || "—"}</td>
                    <td><span className="tag">{item.status}</span></td>
                    <td className="act-col">
                      <button type="button" className="btn-primary btn-sm" onClick={() => handleImportSanbao(item.name)}>
                        拉入精炼
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {tab === "batch" && (
        <div className="detail-grid">
          <section className="detail-section">
            <div className="section-title-row">
              <h2>批量精炼引擎（governed / resolved / Tier A）</h2>
              <span className="tag">ADR-0005 · 断点续跑 · 幂等跳过</span>
            </div>
            {batchPreview && (
              <div className="lc-pipeline" style={{ marginBottom: 14 }}>
                <div className="lc-pipe-card" style={{ borderTopColor: "var(--accent)" }}>
                  <strong className="tabular-nums">{batchPreview.counts.governed}</strong>
                  <span>governed 待物化</span>
                </div>
                <div className="lc-pipe-card" style={{ borderTopColor: "var(--accent)" }}>
                  <strong className="tabular-nums">{batchPreview.counts.resolved_src}</strong>
                  <span>resolved 待物化</span>
                </div>
                <div className="lc-pipe-card" style={{ borderTopColor: "#0D9488" }}>
                  <strong className="tabular-nums">{batchPreview.counts.accio_downloadable}</strong>
                  <span>Accio 可下载真包</span>
                </div>
                <div className="lc-pipe-card" style={{ borderTopColor: "var(--brass-gold)" }}>
                  <strong className="tabular-nums">{batchPreview.counts.tier_a}</strong>
                  <span>Tier A 自创脱敏源</span>
                </div>
                <div className="lc-pipe-card" style={{ borderTopColor: "#0D9488" }}>
                  <strong className="tabular-nums">{batchStatus?.promotion_ready ?? 0}</strong>
                  <span>六门禁全绿待晋升</span>
                </div>
              </div>
            )}
            <div className="oe-toolbar" style={{ flexWrap: "wrap", gap: 10 }}>
              <select className="sb-select" value={batchSource} onChange={(e) => setBatchSource(e.target.value)}>
                <option value="all">全部供给源</option>
                <option value="governed">仅 governed</option>
                <option value="resolved">仅 resolved</option>
                <option value="tier-a">仅 Tier A 自创</option>
              </select>
              <select className="sb-select" value={batchLimit} onChange={(e) => setBatchLimit(Number(e.target.value))}>
                {[10, 20, 40, 80, 160].map((n) => (
                  <option key={n} value={n}>单波 {n} 项</option>
                ))}
              </select>
              <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5 }}>
                <input type="checkbox" checked={batchAccio} onChange={(e) => setBatchAccio(e.target.checked)} />
                自动下载 Accio 官方 zip（仅存精炼沙盒）
              </label>
              <button type="button" className="btn-primary" disabled={batchRunning} onClick={handleRunBatch}>
                <RefreshCw size={14} />{batchRunning ? "批量精炼运行中…" : "运行一波批量精炼"}
              </button>
              <button
                type="button"
                className="btn-primary"
                style={{ background: "#0D9488" }}
                disabled={promoting || !(batchStatus?.promotion_ready || 0)}
                onClick={handleBatchPromote}
              >
                <Upload size={14} />{promoting ? "晋升同步中…" : `批量晋升全绿项 (${batchStatus?.promotion_ready ?? 0})`}
              </button>
            </div>
            {promoteMsg && <div className="market-notice" style={{ marginTop: 10 }}>{promoteMsg}</div>}
            {Object.keys(batchOutcomes).length > 0 && (
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", margin: "10px 0" }}>
                {Object.entries(batchOutcomes).map(([k, v]) => (
                  <span key={k} className="tag">{k}: {v}</span>
                ))}
              </div>
            )}
            {batchResults.length > 0 && (
              <div className="data-table-wrap" style={{ marginTop: 8 }}>
                <table className="data-table">
                  <thead>
                    <tr><th>Skill</th><th>来源</th><th>结果</th><th>门禁</th></tr>
                  </thead>
                  <tbody>
                    {batchResults.map((r) => (
                      <tr key={r.name}>
                        <td className="mono-id">{r.name}</td>
                        <td>{r.status || "—"}</td>
                        <td><span className="tag">{r.outcome}</span></td>
                        <td className="tabular-nums">{r.gates_all_passed === true ? "6/6" : r.gates_all_passed === false ? `缺 ${r.missing?.length ?? 0}` : "—"}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            {batchStatus && batchStatus.waves.length > 0 && (
              <p className="text-muted" style={{ marginTop: 10, fontSize: 12 }}>
                最近波次：{batchStatus.waves[batchStatus.waves.length - 1].ran_at} · 漏斗：
                {Object.entries(batchStatus.funnel).map(([k, v]) => ` ${k}=${v}`).join(" ·")}
              </p>
            )}
          </section>

          <section className="detail-section">
            <div className="section-title-row">
              <h2>82 项多版本歧义智能择优</h2>
              <span className="tag">六维 50% · 规则密度 20% · 结构 15% · 无泄漏 15%</span>
            </div>
            <p className="text-muted" style={{ fontSize: 12.5 }}>
              同名多版本候选按综合得分自动排位；点击行展开四维得分拆解，一键裁决优胜版本进入批量精炼管道。
            </p>
            <div className="data-table-wrap">
              <table className="data-table">
                <thead>
                  <tr><th>Sanbao Name</th><th>候选数</th><th>推荐优胜</th><th>置信度</th><th className="act-col">裁决</th></tr>
                </thead>
                <tbody>
                  {ambiguousItems.map((item) => (
                    <FragmentRow
                      key={item.name}
                      item={item}
                      expanded={ambExpanded === item.name}
                      busy={ambBusy === item.name}
                      onToggle={() => setAmbExpanded(ambExpanded === item.name ? null : item.name)}
                      onVerdict={handleAmbVerdict}
                    />
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}

      {tab === "telemetry_retro" && (
        <div className="detail-grid">
          <section className="detail-section">
            <div className="section-title-row">
              <h2><Activity size={15} />Sanbao 市场拉取热度</h2>
              <span className="tag">无隐私聚合</span>
            </div>
            {telemetry.length === 0 ? (
              <p className="text-muted">暂无拉取遥测记录（访问 `/api/market/v1/skills/.../SKILL.md` 或 `bundle.zip` 后自动累计）。</p>
            ) : (
              <table className="data-table">
                <thead>
                  <tr><th>日期</th><th>Skill ID</th><th className="num-col">预检</th><th className="num-col">下载</th></tr>
                </thead>
                <tbody>
                  {telemetry.slice(0, 12).map((t, idx) => (
                    <tr key={`${t.day}-${t.skill_id}-${idx}`}>
                      <td className="tabular-nums">{t.day}</td>
                      <td className="mono-id">{t.skill_id}</td>
                      <td className="num-col tabular-nums">{t.preview_count}</td>
                      <td className="num-col tabular-nums">{t.bundle_download_count}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}

            <div style={{ marginTop: 20 }}>
              <div className="section-title-row">
                <h2><ShieldAlert size={15} />安全退役引用分析</h2>
              </div>
              <div className="run-inline-form">
                <input
                  className="run-text-input"
                  placeholder="输入待退役 Skill ID（如 cbec-logo-designer）"
                  value={depSkill}
                  onChange={(e) => setDepSkill(e.target.value)}
                />
                <button type="button" className="btn-secondary" onClick={handleCheckDeprecation}>检查下游依赖</button>
              </div>
              {depResult && (
                <div className={`market-notice ${depResult.safe_to_archive ? "success" : "error"}`} style={{ marginTop: 10 }}>
                  {depResult.safe_to_archive
                    ? `${depResult.skill_name} 无活跃下游引用，可安全归档至 archive/。`
                    : `${depResult.skill_name} 仍被 ${depResult.active_reference_count} 处引用（${depResult.references.map((r) => `${r.source}:${r.consumer}`).join(", ")}），阻断直接退役。`}
                </div>
              )}
            </div>
          </section>

          <section className="detail-section">
            <div className="section-title-row">
              <h2><Flame size={15} />M7 实战坑点回流收件箱</h2>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 14 }}>
              <input
                className="run-text-input"
                placeholder="正式 Skill ID（如 cbec-customer-voice-analyzer）"
                value={retroSkill}
                onChange={(e) => setRetroSkill(e.target.value)}
              />
              <input
                className="run-text-input"
                placeholder="实战现象（如 缺失多平台映射时误填平台名）"
                value={retroPhenom}
                onChange={(e) => setRetroPhenom(e.target.value)}
              />
              <button type="button" className="btn-primary btn-sm" onClick={handleAddRetro}>登记坑点（同类自动累加）</button>
            </div>
            <div className="data-table-wrap">
              <table className="data-table">
                <thead>
                  <tr><th>Skill</th><th>现象</th><th className="num-col">复发</th><th className="act-col">操作</th></tr>
                </thead>
                <tbody>
                  {retros.map((ev) => (
                    <tr key={ev.id}>
                      <td className="mono-id">{ev.skill_name}</td>
                      <td>{ev.phenomenon}</td>
                      <td className="num-col tabular-nums">{ev.recurrence_count}</td>
                      <td className="act-col">
                        {ev.linked_submission_id ? (
                          <Link href={localized(`/lifecycle/${ev.linked_submission_id}`)} className="link-arrow-sm">查看修订</Link>
                        ) : (
                          <button type="button" className="oe-mini" onClick={() => handleSpawnFromRetro(ev.id)}>
                            <RefreshCw size={12} />拉起迭代
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}

      {tab === "catalog" && (
        <>
          {STAGE_ORDER.map((stage) => {
            const items = grouped[stage];
            if (items.length === 0) return null;
            const meta = STAGE_META[stage];
            return (
              <section key={stage} className="lc-stage">
                <div className="lc-stage-head">
                  <h2><span className="lc-dot" style={{ background: meta.color }} />{meta.title}</h2>
                  <span className="lc-count tabular-nums">{items.length}</span>
                  <p className="lc-hint">{meta.hint}</p>
                </div>
                <div className="lc-grid">
                  {items.map((item) => (
                    <div key={item.path} className="lc-card">
                      <div className="lc-card-top">
                        <span className="lc-name" title={item.path}>{item.name}</span>
                        {item.complexity && (
                          <span className="lc-badge">{COMPLEXITY_LABELS[item.complexity] || item.complexity}</span>
                        )}
                      </div>
                      <p className="lc-desc">{item.description || "（无描述）"}</p>
                    </div>
                  ))}
                </div>
              </section>
            );
          })}
        </>
      )}

      {intakeOpen && (
        <div className="xs-backdrop" onClick={() => setIntakeOpen(false)}>
          <aside className="xs-drawer" onClick={(e) => e.stopPropagation()} aria-label="导入外部 Skill">
            <header className="xs-head">
              <div className="xs-head-main">
                <div className="xs-head-title">导入外部 Skill 进入精炼流水线</div>
                <div className="xs-head-sub">自动运行同源双胞胎检测、安全主权扫描与六维质量体检</div>
              </div>
              <button type="button" className="xs-close" onClick={() => setIntakeOpen(false)}><X size={18} /></button>
            </header>
            <div className="xs-body" style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div style={{ display: "flex", gap: 8 }}>
                <button type="button" className={intakeMode === "paste" ? "btn-primary btn-sm" : "btn-secondary btn-sm"} onClick={() => setIntakeMode("paste")}>
                  粘贴 SKILL.md / HTTPS URL
                </button>
                <button type="button" className={intakeMode === "upload" ? "btn-primary btn-sm" : "btn-secondary btn-sm"} onClick={() => setIntakeMode("upload")}>
                  <Upload size={13} />上传 .zip / .md 包
                </button>
              </div>
              <label style={{ fontSize: 12.5, fontWeight: 600 }}>
                目标 Skill ID (kebab-case, ≤63 字符)
                <input
                  className="run-text-input"
                  style={{ width: "100%", marginTop: 4 }}
                  placeholder="如 my-external-amazon-auditor"
                  value={targetName}
                  onChange={(e) => setTargetName(e.target.value)}
                />
              </label>
              {intakeMode === "paste" ? (
                <>
                  <label style={{ fontSize: 12.5, fontWeight: 600 }}>
                    来源 HTTPS URL（可选，正文留空则自动拉取）
                    <input
                      className="run-text-input"
                      style={{ width: "100%", marginTop: 4 }}
                      placeholder="https://raw.githubusercontent.com/.../SKILL.md"
                      value={sourceUrl}
                      onChange={(e) => setSourceUrl(e.target.value)}
                    />
                  </label>
                  <label style={{ fontSize: 12.5, fontWeight: 600 }}>
                    SKILL.md 正文
                    <textarea
                      className="rf-editor-area"
                      style={{ minHeight: 260, marginTop: 4 }}
                      placeholder="---&#10;name: ...&#10;description: ...&#10;---"
                      value={pasteMd}
                      onChange={(e) => setPasteMd(e.target.value)}
                    />
                  </label>
                </>
              ) : (
                <label style={{ fontSize: 12.5, fontWeight: 600 }}>
                  选择本地 .zip 或 .md 文件
                  <input
                    type="file"
                    accept=".zip,.md"
                    style={{ display: "block", marginTop: 8 }}
                    onChange={(e) => setUploadFile(e.target.files?.[0] || null)}
                  />
                </label>
              )}
              <button type="button" className="btn-primary" disabled={submitting} onClick={handleIntakeSubmit}>
                <CheckCircle2 size={15} />{submitting ? "导入并运行体检中…" : "导入并进入精炼工坊"}
              </button>
            </div>
          </aside>
        </div>
      )}
    </>
  );
}


function FragmentRow({
  item,
  expanded,
  busy,
  onToggle,
  onVerdict,
}: {
  item: AmbiguousItem;
  expanded: boolean;
  busy: boolean;
  onToggle: () => void;
  onVerdict: (name: string, winnerIndex: number | null) => void;
}) {
  const winner = item.candidates.find((c) => c.index === item.winner_index);
  return (
    <>
      <tr onClick={onToggle} style={{ cursor: "pointer" }}>
        <td className="mono-id">{item.name}</td>
        <td className="tabular-nums">{item.candidates.length}</td>
        <td className="tabular-nums">{winner ? `${winner.composite.toFixed(1)} 分` : "—"}</td>
        <td>
          <span className="tag" style={{ borderColor: item.confidence === "high" ? "#0D9488" : item.confidence === "medium" ? "var(--brass-gold)" : "var(--storm-gray)" }}>
            {item.confidence}{item.margin != null ? ` +${item.margin}` : ""}
          </span>
        </td>
        <td className="act-col">
          <button
            type="button"
            className="btn-primary btn-sm"
            disabled={busy || item.winner_index == null}
            onClick={(e) => {
              e.stopPropagation();
              onVerdict(item.name, item.winner_index);
            }}
          >
            {busy ? "裁决入库中…" : "采纳推荐优胜"}
          </button>
        </td>
      </tr>
      {expanded && (
        <tr>
          <td colSpan={5}>
            <div className="data-table-wrap" style={{ margin: "4px 0 10px" }}>
              <table className="data-table">
                <thead>
                  <tr><th>#</th><th>来源库</th><th>综合</th><th>六维</th><th>规则密度</th><th>结构</th><th>无泄漏</th><th>安全 P0/P1/P2</th></tr>
                  </thead>
                <tbody>
                  {item.candidates.map((c) => (
                    <tr key={c.index} style={{ background: c.index === item.winner_index ? "rgba(13,148,136,0.08)" : undefined }}>
                      <td className="tabular-nums">{c.index}</td>
                      <td>{c.root_kind}</td>
                      <td className="tabular-nums"><strong>{c.composite.toFixed(1)}</strong></td>
                      <td className="tabular-nums">{c.breakdown?.doctor?.toFixed(1) ?? "—"}</td>
                      <td className="tabular-nums">{c.breakdown?.rules?.toFixed(1) ?? "—"}</td>
                      <td className="tabular-nums">{c.breakdown?.structure?.toFixed(1) ?? "—"}</td>
                      <td className="tabular-nums">{c.breakdown?.leak_free?.toFixed(1) ?? "—"}</td>
                      <td className="tabular-nums">
                        {c.security_counts ? `${c.security_counts.P0}/${c.security_counts.P1}/${c.security_counts.P2}` : "—"}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </td>
        </tr>
      )}
    </>
  );
}

