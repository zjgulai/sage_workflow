"use client";

import { useCallback, useEffect, useState } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import {
  ArrowLeft,
  CheckCircle2,
  Download,
  Play,
  Rocket,
  Save,
  ShieldCheck,
  Sparkles,
  Trash2,
} from "lucide-react";
import { api } from "@/lib/api";
import { RefinerySubmissionDetail, TaxonomyData } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

type StudioTab = "health" | "editor" | "rules" | "routing_eval" | "release";

const GATE_LABELS: Record<string, string> = {
  triage_dedup: "G1 同源分诊去重",
  security_spector: "G2 安全与宿主主权",
  schema_doctor: "G3 结构与六维医生",
  rule_fidelity: "G4 原子规则保真",
  routing_sandbox: "G5 81+1 路由沙盒",
  graded_eval: "G6 分级行为验收",
};

export default function RefineryStudioPage() {
  const params = useParams();
  const locale = useLocale();
  const submissionId = params.id as string;
  const localized = (href: string) => withLocale(locale, href);

  const [detail, setDetail] = useState<RefinerySubmissionDetail | null>(null);
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);
  const [tab, setTab] = useState<StudioTab>("health");
  const [editorMd, setEditorMd] = useState("");
  const [changeNote, setChangeNote] = useState("");
  const [busy, setBusy] = useState(false);
  const [notice, setNotice] = useState<{ type: "success" | "error"; text: string } | null>(null);

  const [newQuery, setNewQuery] = useState("");
  const [newKind, setNewKind] = useState<"positive" | "hard_negative">("positive");
  const [routingOut, setRoutingOut] = useState<Record<string, any> | null>(null);

  const [evalGrade, setEvalGrade] = useState<"L1" | "L2" | "L3">("L1");
  const [evalNote, setEvalNote] = useState("");
  const [evalBudget, setEvalBudget] = useState("0.50");
  const [evalTokenBudget, setEvalTokenBudget] = useState("200000");
  const [xpertExecute, setXpertExecute] = useState(false);

  const [scenarioKey, setScenarioKey] = useState("");
  const [expertIds, setExpertIds] = useState<string[]>([]);

  const load = useCallback(async () => {
    const [dResp, tResp] = await Promise.all([
      api.getRefineryDetail(submissionId),
      api.getTaxonomy().catch(() => null),
    ]);
    const d = dResp.data;
    setDetail(d);
    setEditorMd(d.skill_md);
    setEvalGrade(d.eval_grade || "L1");
    setScenarioKey(d.assigned_scenario || "");
    setExpertIds(d.assigned_experts || []);
    if (tResp) setTaxonomy(tResp);
  }, [submissionId]);

  useEffect(() => {
    load().catch(() => setDetail(null));
  }, [load]);

  const handleNormalize = async () => {
    setBusy(true);
    setNotice(null);
    try {
      await api.createRefineryRevision(submissionId, {
        skill_md_content: editorMd,
        apply_deterministic_normalize: true,
        change_note: "一键确定性规范化清洗（去 DSH / 补契约 / 补骨架）",
      });
      await load();
      setNotice({ type: "success", text: "已生成新修订并自动重跑安全与六维门禁。" });
    } catch (e) {
      setNotice({ type: "error", text: e instanceof Error ? e.message : "操作失败" });
    } finally {
      setBusy(false);
    }
  };

  const handleSaveRevision = async () => {
    setBusy(true);
    setNotice(null);
    try {
      await api.createRefineryRevision(submissionId, {
        skill_md_content: editorMd,
        change_note: changeNote || "手工修订 SKILL.md",
      });
      setChangeNote("");
      await load();
      setNotice({ type: "success", text: "新修订已保存并重算 G1–G4 门禁。" });
    } catch (e) {
      setNotice({ type: "error", text: e instanceof Error ? e.message : "保存失败" });
    } finally {
      setBusy(false);
    }
  };

  const handleRuleUpdate = async (ruleId: string, disposition: string) => {
    const reason = disposition === "DROPPED" ? window.prompt("请填写丢弃该规则的原因：") || "" : "";
    if (disposition === "DROPPED" && !reason.trim()) return;
    await api.updateRefineryRule(submissionId, ruleId, { disposition, reason });
    await load();
  };

  const handleAddCase = async () => {
    if (!newQuery.trim()) return;
    await api.addRefineryRoutingCase(submissionId, { kind: newKind, query: newQuery.trim() });
    setNewQuery("");
    await load();
  };

  const handleSimulateRouting = async () => {
    setBusy(true);
    setNotice(null);
    try {
      const res = await api.simulateRefineryRouting(submissionId);
      setRoutingOut(res);
      await load();
      setNotice({
        type: res.status === "pass" ? "success" : "error",
        text: res.status === "pass" ? "81+1 路由沙盒零回归通过！" : "路由沙盒未通过，请查看冲突与缺失项。",
      });
    } finally {
      setBusy(false);
    }
  };

  const handleEvaluate = async () => {
    setBusy(true);
    setNotice(null);
    try {
      const res = await api.evaluateRefinerySubmission(submissionId, {
        grade: evalGrade,
        reviewer_note: evalNote,
        max_budget_usd: Number(evalBudget) || 0.5,
        max_token_units: Number(evalTokenBudget) || 200000,
        checklist_passed: true,
        xpert_execute: xpertExecute,
      });
      await load();
      setNotice({
        type: res.status === "pass" ? "success" : "error",
        text: `${evalGrade} 分级评测结果：${res.status} (${res.score}分)`,
      });
    } catch (e) {
      setNotice({ type: "error", text: e instanceof Error ? e.message : "评测失败" });
    } finally {
      setBusy(false);
    }
  };

  const handleSaveAssignment = async () => {
    await api.updateRefineryAssignment(submissionId, {
      assigned_scenario: scenarioKey || null,
      assigned_experts: expertIds,
    });
    await load();
    setNotice({ type: "success", text: "已保存 Sanbao 业务场景与数字员工归位。" });
  };

  const handlePromote = async (mode: "auto" | "canary_overlay" | "local_git") => {
    setBusy(true);
    setNotice(null);
    try {
      const res = await api.promoteRefinerySubmission(submissionId, mode);
      await load();
      setNotice({ type: "success", text: `发布成功：${JSON.stringify(res.data)}` });
    } catch (e) {
      setNotice({ type: "error", text: e instanceof Error ? e.message : "发布被门禁阻断" });
    } finally {
      setBusy(false);
    }
  };

  if (!detail) {
    return <div className="empty-state"><h2>加载精炼工坊…</h2></div>;
  }

  const gates = detail.gates_summary.gates || {};
  const gradedMetrics = gates.graded_eval?.metrics || {};
  const xpertPlan = gradedMetrics.xpert_exam_plan;
  const xpertExecution = gradedMetrics.xpert_l2;
  const xpertSummary = xpertExecution?.three_arm_summary;

  return (
    <div>
      <div className="detail-header" style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <Link href={localized("/lifecycle")} className="back-link">
          <ArrowLeft size={14} />返回精炼工作台
        </Link>
        <span className="mono-tag">state: {detail.state} · rev-{detail.gates_summary.rev_number}</span>
      </div>

      <div className="page-header">
        <h1 className="mono-id">{detail.target_skill_name}</h1>
        <p className="lead">{detail.display_name} · 来源：{detail.intake_source_type} ({detail.intake_source_ref})</p>
      </div>

      {notice && <div className={`market-notice ${notice.type}`}>{notice.text}</div>}

      <div className="rf-studio-grid">
        <aside className="rf-gate-rail">
          <h3 style={{ fontSize: 14, fontWeight: 700 }}>六道 Fail-Closed 门禁</h3>
          <div className="rf-gate-list">
            {Object.entries(GATE_LABELS).map(([k, label]) => {
              const g = gates[k] || { status: "missing", score: 0 };
              return (
                <div key={k} className="rf-gate-row">
                  <span style={{ display: "inline-flex", alignItems: "center", gap: 7 }}>
                    <span className={`rf-gate-dot ${g.status}`} />
                    {label}
                  </span>
                  <span className="tabular-nums">{g.status} ({g.score})</span>
                </div>
              );
            })}
          </div>
          <div style={{ marginTop: 14, display: "flex", flexDirection: "column", gap: 8 }}>
            <button type="button" className="btn-primary btn-sm" disabled={busy} onClick={handleNormalize}>
              <Sparkles size={13} />一键确定性清洗
            </button>
            <a href={api.refineryPromotionBundleUrl(submissionId)} download className="btn-secondary btn-sm">
              <Download size={13} />导出 Git 晋升包
            </a>
          </div>
        </aside>

        <section>
          <div className="report-section-tabs" style={{ marginBottom: 16 }}>
            <button type="button" className={tab === "health" ? "active" : ""} onClick={() => setTab("health")}>1. 体检与分诊</button>
            <button type="button" className={tab === "editor" ? "active" : ""} onClick={() => setTab("editor")}>2. 编辑器 & Diff</button>
            <button type="button" className={tab === "rules" ? "active" : ""} onClick={() => setTab("rules")}>3. 原子规则 ({detail.rules.length})</button>
            <button type="button" className={tab === "routing_eval" ? "active" : ""} onClick={() => setTab("routing_eval")}>4. 路由沙盒 & 评测</button>
            <button type="button" className={tab === "release" ? "active" : ""} onClick={() => setTab("release")}>5. Sanbao 预览 & 发布</button>
          </div>

          {tab === "health" && (
            <div className="detail-grid">
              <div className="detail-section">
                <h2>同源双胞胎检测 & 立项分诊</h2>
                <p style={{ marginBottom: 8 }}>当前裁决：<strong>{detail.triage_decision}</strong> {detail.merge_target_skill ? `→ ${detail.merge_target_skill}` : ""}</p>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 12 }}>
                  {(["create_new", "merge_existing", "doc_only", "reject"] as const).map((dec) => (
                    <button
                      key={dec}
                      type="button"
                      className={detail.triage_decision === dec ? "btn-primary btn-sm" : "btn-secondary btn-sm"}
                      onClick={async () => {
                        await api.updateRefineryTriage(submissionId, { triage_decision: dec, merge_target_skill: detail.twins[0]?.skill_name || null });
                        load();
                      }}
                    >
                      {dec}
                    </button>
                  ))}
                </div>
                {detail.twins.map((t) => (
                  <div key={t.skill_name} className="xs-asset-row">
                    <span className="mono-id">{t.skill_name}</span>
                    <span className="tabular-nums">相似度 {(t.similarity * 100).toFixed(0)}%</span>
                  </div>
                ))}
              </div>

              <div className="detail-section">
                <h2>安全主权 & 六维结构扣分明细</h2>
                {[...(gates.security_spector?.findings || []), ...(gates.schema_doctor?.findings || [])].length === 0 ? (
                  <p className="text-muted">零安全告警，六维结构全部通过。</p>
                ) : (
                  [...(gates.security_spector?.findings || []), ...(gates.schema_doctor?.findings || [])].map((f, i) => (
                    <div key={i} className="xs-asset-row" style={{ alignItems: "flex-start" }}>
                      <span>
                        <strong className="tag" style={{ marginRight: 6 }}>{f.severity || "info"}</strong>
                        {f.file ? `${f.file}:${f.line || 1} ` : ""}{f.message}
                      </span>
                    </div>
                  ))
                )}
              </div>
            </div>
          )}

          {tab === "editor" && (
            <div className="detail-section">
              <div className="section-title-row">
                <h2>编辑 SKILL.md（保存即生成不可变新修订并重跑门禁）</h2>
                <div style={{ display: "flex", gap: 8 }}>
                  <input
                    className="run-text-input"
                    style={{ width: 220 }}
                    placeholder="修订说明..."
                    value={changeNote}
                    onChange={(e) => setChangeNote(e.target.value)}
                  />
                  <button type="button" className="btn-primary btn-sm" disabled={busy} onClick={handleSaveRevision}>
                    <Save size={13} />保存新修订
                  </button>
                </div>
              </div>
              <textarea className="rf-editor-area" value={editorMd} onChange={(e) => setEditorMd(e.target.value)} />
              <h3 style={{ margin: "16px 0 8px", fontSize: 14 }}>与外部原稿逐行 Diff</h3>
              <div className="rf-diff-box">
                {detail.diff.length === 0 ? "当前修订与初始外部原稿一致。" : detail.diff.map((d, i) => (
                  <div key={i} className={`rf-diff-line ${d.type}`}>{d.line}</div>
                ))}
              </div>
            </div>
          )}

          {tab === "rules" && (
            <div className="detail-section">
              <h2>原子规则迁移保真台账（全部核销后 G4 绿灯）</h2>
              {detail.rules.length === 0 ? (
                <p className="text-muted">原稿未提取到定量阈值或硬性约束规则，G4 自动放行。</p>
              ) : (
                <table className="data-table">
                  <thead>
                    <tr><th>编号</th><th>原稿锚点</th><th>规则原文</th><th>状态</th><th className="act-col">核销</th></tr>
                  </thead>
                  <tbody>
                    {detail.rules.map((r) => (
                      <tr key={r.id}>
                        <td className="mono-id">{r.rule_code}</td>
                        <td style={{ fontSize: 11.5 }}>{r.source_anchor}</td>
                        <td>{r.rule_text}</td>
                        <td><span className="tag">{r.disposition}</span></td>
                        <td className="act-col">
                          <div style={{ display: "flex", gap: 4, justifyContent: "flex-end" }}>
                            {(["MIGRATED", "REWRITTEN", "DROPPED"] as const).map((disp) => (
                              <button key={disp} type="button" className="oe-mini" onClick={() => handleRuleUpdate(r.id, disp)}>
                                {disp}
                              </button>
                            ))}
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}

          {tab === "routing_eval" && (
            <div className="detail-grid">
              <div className="detail-section">
                <h2>What-If 81+1 路由碰撞沙盒</h2>
                <div className="run-inline-form" style={{ marginBottom: 10 }}>
                  <select className="sb-select" value={newKind} onChange={(e) => setNewKind(e.target.value as "positive" | "hard_negative")}>
                    <option value="positive">正例 (≥3)</option>
                    <option value="hard_negative">近邻负例 (≥2)</option>
                  </select>
                  <input
                    className="run-text-input"
                    placeholder="输入真实用户口吻查询..."
                    value={newQuery}
                    onChange={(e) => setNewQuery(e.target.value)}
                  />
                  <button type="button" className="btn-secondary btn-sm" onClick={handleAddCase}>添加</button>
                </div>
                {detail.routing_cases.map((c) => (
                  <div key={c.id} className="xs-asset-row">
                    <span><strong className="tag">{c.kind}</strong> {c.query}</span>
                    <button type="button" className="oe-mini" onClick={async () => { await api.deleteRefineryRoutingCase(submissionId, c.id); load(); }}>
                      <Trash2 size={12} />
                    </button>
                  </div>
                ))}
                <button type="button" className="btn-primary" style={{ marginTop: 12 }} disabled={busy} onClick={handleSimulateRouting}>
                  <Play size={14} />运行 81+1 全库碰撞仿真
                </button>
                {routingOut && (
                  <div className="rf-diff-box" style={{ marginTop: 10 }}>
                    {JSON.stringify(routingOut.metrics, null, 2)}
                  </div>
                )}
              </div>

              <div className="detail-section">
                <h2>G6 分级评测与预算硬熔断</h2>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <select className="sb-select" value={evalGrade} onChange={(e) => setEvalGrade(e.target.value as "L1" | "L2" | "L3")}>
                    <option value="L1">L1 · 客观契约与结构断言（零成本）</option>
                    <option value="L2">L2 · 真实任务对照（预注册预算上限）</option>
                    <option value="L3">L3 · 结构化人工验收核销</option>
                  </select>
                  {evalGrade === "L2" && (
                    <>
                      <input className="run-text-input" value={evalBudget} onChange={(e) => setEvalBudget(e.target.value)} placeholder="单次 USD 预算上限（默认 0.50）" />
                      <input className="run-text-input" value={evalTokenBudget} onChange={(e) => setEvalTokenBudget(e.target.value)} placeholder="单次 token 硬上限（默认 200000）" />
                      <label style={{ display: "flex", gap: 7, alignItems: "center", fontSize: 12.5 }}>
                        <input type="checkbox" checked={xpertExecute} onChange={(e) => setXpertExecute(e.target.checked)} />
                        真实执行 xpert 三臂考场（调用本地 Claude，按预注册预算扣费；不勾选仅生成考场计划）
                      </label>
                    </>
                  )}
                  <textarea
                    className="rf-editor-area"
                    style={{ minHeight: 120 }}
                    placeholder="输入任务验证结论、用例输出摘要或人工审校意见..."
                    value={evalNote}
                    onChange={(e) => setEvalNote(e.target.value)}
                  />
                  <button type="button" className="btn-primary" disabled={busy} onClick={handleEvaluate}>
                    <CheckCircle2 size={14} />执行并锁定当前修订验收
                  </button>
                </div>

                {xpertPlan && (
                  <div style={{ marginTop: 16, paddingTop: 14, borderTop: "1px solid var(--line)" }}>
                    <h3 style={{ fontSize: 14, marginBottom: 8 }}>xpert 精选考场</h3>
                    <div className="xs-asset-row"><span>正例考卷</span><span className="mono-id">{xpertPlan.exam?.tid} · {xpertPlan.exam?.s2} / {xpertPlan.exam?.s3}</span></div>
                    <div className="xs-asset-row"><span>跨场景 hard-negative</span><span className="mono-id">{xpertPlan.hard_negative?.tid} · {xpertPlan.hard_negative?.source_scenario_key}</span></div>
                    <div className="xs-asset-row"><span>指纹契约</span><span className="mono-id">skill:{String(xpertPlan.fingerprint_contract?.skill_sha256 || "").slice(0, 12)} · task:{xpertPlan.fingerprint_contract?.task_id}</span></div>
                    <div className="xs-asset-row"><span>硬熔断</span><span className="tabular-nums">${xpertPlan.budget_contract?.max_cost_usd} / {xpertPlan.budget_contract?.max_token_units} tokens</span></div>
                  </div>
                )}

                {xpertSummary && (
                  <div style={{ marginTop: 16, paddingTop: 14, borderTop: "1px solid var(--line)" }}>
                    <h3 style={{ fontSize: 14, marginBottom: 8 }}>三臂业务增益读数</h3>
                    <table className="data-table">
                      <thead><tr><th>臂</th><th>必需项通过率</th><th>边界</th><th>成本</th></tr></thead>
                      <tbody>
                        {Object.entries(xpertSummary.arms || {}).map(([arm, row]: [string, any]) => (
                          <tr key={arm}>
                            <td className="mono-id">{arm}</td>
                            <td className="tabular-nums">{row.pass_rate == null ? "—" : `${(row.pass_rate * 100).toFixed(1)}%`} ({row.required_passed}/{row.required_total})</td>
                            <td>{row.boundary_passed === false ? "fail" : row.boundary_passed ? "pass" : "—"}</td>
                            <td className="tabular-nums">${Number(row.cost_usd || 0).toFixed(4)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    <p style={{ marginTop: 8, fontSize: 12.5 }}>
                      <strong>{xpertSummary.business_gain?.conclusion}</strong>：{xpertSummary.business_gain?.explanation}
                    </p>
                    <p style={{ fontSize: 12, color: "var(--text-3)" }}>
                      缓存命中 {xpertSummary.cache?.hits ?? 0} / 未命中 {xpertSummary.cache?.misses ?? 0}；计费等价成本 ${Number(xpertSummary.cost?.total_cost_usd || 0).toFixed(4)}，token {xpertSummary.cost?.total_token_units ?? 0}。
                    </p>
                  </div>
                )}
              </div>
            </div>
          )}

          {tab === "release" && (
            <div className="detail-grid">
              <div className="detail-section">
                <h2>Sanbao 场景与数字员工归位</h2>
                <label style={{ display: "block", fontSize: 12.5, fontWeight: 600, marginBottom: 10 }}>
                  业务场景家族
                  <select className="sb-select" style={{ width: "100%", marginTop: 4 }} value={scenarioKey} onChange={(e) => setScenarioKey(e.target.value)}>
                    <option value="">请选择场景家族…</option>
                    {(taxonomy?.scenarios || []).map((sc) => (
                      <option key={sc.key} value={sc.key}>{sc.letter} {sc.title}</option>
                    ))}
                  </select>
                </label>
                <div style={{ fontSize: 12.5, fontWeight: 600, marginBottom: 6 }}>归属数字员工（可多选）</div>
                <div className="ot-chips" style={{ maxHeight: 180, overflowY: "auto", marginBottom: 12 }}>
                  {(taxonomy?.experts || []).slice(0, 30).map((exp) => {
                    const active = expertIds.includes(exp.id);
                    return (
                      <button
                        key={exp.id}
                        type="button"
                        className={`filter-pill ${active ? "active" : ""}`}
                        onClick={() => setExpertIds((prev) => (active ? prev.filter((x) => x !== exp.id) : [...prev, exp.id]))}
                      >
                        {exp.display_alias || exp.alias} ({exp.id})
                      </button>
                    );
                  })}
                </div>
                <button type="button" className="btn-secondary btn-sm" onClick={handleSaveAssignment}>保存归位配置</button>

                <div style={{ marginTop: 18, paddingTop: 14, borderTop: "1px solid var(--line)" }}>
                  <h3 style={{ fontSize: 14, marginBottom: 8 }}><Rocket size={14} /> 发布到 Sanbao 市场</h3>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    <button type="button" className="btn-primary" disabled={!detail.gates_summary.all_passed || busy} onClick={() => handlePromote("auto")}>
                      <ShieldCheck size={14} />一键受控发布（自动识别环境）
                    </button>
                    <button type="button" className="btn-secondary" disabled={!detail.gates_summary.all_passed || busy} onClick={() => handlePromote("canary_overlay")}>
                      开启云端 Canary 灰度 (72h)
                    </button>
                  </div>
                  {!detail.gates_summary.all_passed && (
                    <p style={{ marginTop: 8, fontSize: 12, color: "var(--customs-red)" }}>
                      尚缺通过项：{detail.gates_summary.missing.join(", ")}
                    </p>
                  )}
                </div>
              </div>

              <div className="detail-section">
                <h2>Sanbao 60K 自包含编译预览 ({detail.compiled_skill_md.length} chars · {detail.bundle_files.length}/16 文件)</h2>
                <pre className="xs-pre" style={{ maxHeight: 460, overflow: "auto" }}>{detail.compiled_skill_md}</pre>
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
}
