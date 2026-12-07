"use client";

import { useState, useEffect } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowRight } from "lucide-react";
import { api } from "@/lib/api";
import { HomeDiagnosticsData } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";
import {
  RadarChart,
  PolarGrid,
  PolarAngleAxis,
  PolarRadiusAxis,
  Radar,
  ResponsiveContainer,
} from "recharts";

export default function Diagnostic() {
  const locale = useLocale();
  const isEn = locale === "en";
  const [diag, setDiag] = useState<HomeDiagnosticsData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    api
      .getHomeDiagnostics()
      .then((d) => {
        setDiag(d);
        setLoading(false);
      })
      .catch(() => {
        setError(true);
        setLoading(false);
      });
  }, []);

  const total = diag?.total_skills || 1;
  const passCnt = diag?.tier_counts.pass ?? 0;
  const warnCnt = diag?.tier_counts.warn ?? 0;
  const failCnt = diag?.tier_counts.fail ?? 0;
  const hit1Pct =
    diag?.routing.available && diag.routing.hit_at_1 != null
      ? `${(diag.routing.hit_at_1 * 100).toFixed(1)}%`
      : "—";

  return (
    <>
      <div className="page-header">
        <h1>{isEn ? "Governance & Readiness Diagnostics" : "诊断中心"}</h1>
        <p className="lead">
          {isEn
            ? "Live multi-dimensional audit computed from Runtime Registry, Sanbao Market Compiler, and lexical routing benchmarks."
            : "基于 Runtime Registry、Sanbao 市场编译器与词法路由基准实时聚合的全库质量审计（零静态 Mock 数据）。"}
        </p>
      </div>

      {loading ? (
        <div className="stats-row">
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="skeleton" style={{ height: 88 }} />
          ))}
        </div>
      ) : error || !diag ? (
        <div className="empty-state">
          <h2>{isEn ? "Diagnostics Unavailable" : "无法连接诊断服务"}</h2>
          <p>{isEn ? "Verify backend API connectivity." : "请确认后端服务已启动并已完成索引同步。"}</p>
        </div>
      ) : (
        <>
          <div className="stats-row">
            <div className="stat-card">
              <div className="val tabular-nums">
                {diag.governance.sanbao_market_ready} / {diag.total_skills}
              </div>
              <div className="label">{isEn ? "Sanbao Market Ready" : "Sanbao 合规可安装"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">{diag.mean_score}</div>
              <div className="label">{isEn ? "Mean Readiness Score" : "全库工程就绪均分"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">{hit1Pct}</div>
              <div className="label">
                {isEn
                  ? `Lexical Routing Hit@1 (${diag.routing.n_cases} cases)`
                  : `词法路由 Hit@1（${diag.routing.n_cases} 例基准）`}
              </div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">
                {diag.governance.expert_bridged} / {diag.total_skills}
              </div>
              <div className="label">{isEn ? "Mapped to Sanbao Experts" : "已归位 Sanbao 专家技能"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">
                {diag.governance.executable_typed_contracts} / {diag.governance.executable_entrypoints}
              </div>
              <div className="label">{isEn ? "Executable S5 Strong Contracts" : "可执行技能 S5 强契约"}</div>
            </div>
            <div className="stat-card">
              <div className="val tabular-nums">
                {diag.governance.executable_eval_badges} / {diag.governance.executable_entrypoints}
              </div>
              <div className="label">{isEn ? "Executable Evidence Badges" : "可执行技能实证徽章"}</div>
            </div>
          </div>

          <div className="detail-grid">
            <section className="detail-section">
              <div className="section-title-row">
                <h2>{isEn ? "6-Dimension Live Readiness Radar" : "六维实时工程就绪度"}</h2>
                <span className="tag">{isEn ? "Live Registry" : "实时计算"}</span>
              </div>
              <div className="chart-box-tall">
                <ResponsiveContainer>
                  <RadarChart data={diag.radar}>
                    <PolarGrid stroke="rgba(11, 25, 20, 0.12)" />
                    <PolarAngleAxis dataKey="dimension" tick={{ fontSize: 11, fill: "#263B32" }} />
                    <PolarRadiusAxis angle={30} domain={[0, 100]} tick={{ fontSize: 10, fill: "#526B60" }} />
                    <Radar
                      dataKey="score"
                      stroke="#0D6E4F"
                      strokeWidth={2}
                      fill="#0D6E4F"
                      fillOpacity={0.2}
                      animationDuration={500}
                    />
                  </RadarChart>
                </ResponsiveContainer>
              </div>
              <div className="radar-weight-strip">
                {diag.radar.map((d) => (
                  <span key={d.dimension} className="tag tabular-nums">
                    {d.dimension} · {d.weight}
                  </span>
                ))}
              </div>
            </section>

            <section className="detail-section">
              <div className="section-title-row">
                <h2>{isEn ? "Priority Optimization Queue" : "优先补强与关注队列"}</h2>
                <span className="tag">{isEn ? "Lowest Score First" : "按真实就绪分升序"}</span>
              </div>
              <div className="data-table-wrap">
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>Skill ID</th>
                      <th className="num-col">{isEn ? "Score" : "就绪分"}</th>
                      <th className="num-col">Hit@1</th>
                      <th>{isEn ? "Observed Gaps" : "实测待补项"}</th>
                      <th className="act-col">{isEn ? "Inspect" : "操作"}</th>
                    </tr>
                  </thead>
                  <tbody>
                    {diag.attention_skills.slice(0, 10).map((s) => (
                      <tr key={s.name}>
                        <td className="mono-id">{s.name}</td>
                        <td className="num-col tabular-nums">
                          <span
                            className={`score-pill ${
                              s.score >= 85 ? "pass" : s.score >= 70 ? "warn" : "fail"
                            }`}
                          >
                            {s.score}
                          </span>
                        </td>
                        <td className="num-col tabular-nums">{(s.routing_hit1 * 100).toFixed(0)}%</td>
                        <td style={{ fontSize: 11.5, color: "var(--muted)" }}>
                          {s.issues.length > 0 ? s.issues.join(", ") : "—"}
                        </td>
                        <td className="act-col">
                          <Link href={withLocale(locale, `/catalog/${s.name}`)} className="link-arrow-sm">
                            {isEn ? "View" : "查看"} <ArrowRight size={12} />
                          </Link>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>

          <section className="detail-section" style={{ marginTop: 18 }}>
            <div className="section-title-row">
              <h2>{isEn ? "Catalog Quality Distribution" : "全库质量梯队实时分布"}</h2>
              <span className="tabular-nums">
                {isEn
                  ? `I/O Contracts: ${diag.governance.io_contract_complete}/${diag.total_skills} · Entrypoints: ${diag.governance.executable_entrypoints}/${diag.total_skills}`
                  : `I/O 契约完整：${diag.governance.io_contract_complete}/${diag.total_skills} · 脚本入口：${diag.governance.executable_entrypoints}/${diag.total_skills}`}
              </span>
            </div>
            <div className="segmented-meter" aria-label="评分分布比例条">
              <div className="meter-seg pass" style={{ flex: Math.max(passCnt, 0.1) }} />
              <div className="meter-seg warn" style={{ flex: Math.max(warnCnt, 0.01) }} />
              <div className="meter-seg fail" style={{ flex: Math.max(failCnt, 0.01) }} />
            </div>
            <div className="meter-legend">
              <span className="meter-legend-item">
                <span className="domain-dot" style={{ background: "var(--signal-green)" }} />
                {isEn ? "Production Ready (≥ 85):" : "准入达标 (≥ 85 分):"}{" "}
                <strong className="tabular-nums">
                  {passCnt} ({((passCnt / total) * 100).toFixed(1)}%)
                </strong>
              </span>
              <span className="meter-legend-item">
                <span className="domain-dot" style={{ background: "var(--brass-gold)" }} />
                {isEn ? "Needs Refinement (70–84):" : "待补强优化 (70–84 分):"}{" "}
                <strong className="tabular-nums">
                  {warnCnt} ({((warnCnt / total) * 100).toFixed(1)}%)
                </strong>
              </span>
              <span className="meter-legend-item">
                <span className="domain-dot" style={{ background: "var(--customs-red)" }} />
                {isEn ? "Blocked (< 70):" : "阻断重构 (< 70 分):"}{" "}
                <strong className="tabular-nums">
                  {failCnt} ({((failCnt / total) * 100).toFixed(1)}%)
                </strong>
              </span>
            </div>
          </section>
        </>
      )}
    </>
  );
}
