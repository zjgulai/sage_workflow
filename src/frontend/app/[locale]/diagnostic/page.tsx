"use client";
import { useState, useEffect } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowRight } from "lucide-react";
import { api } from "@/lib/api";
import { HomeStats } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";
import {
  RadarChart,
  PolarGrid,
  PolarAngleAxis,
  PolarRadiusAxis,
  Radar,
  ResponsiveContainer,
} from "recharts";

const RADAR_DATA = [
  { dimension: "Schema合规", score: 90, weight: "20%" },
  { dimension: "Frontmatter质量", score: 88, weight: "25%" },
  { dimension: "Body内容", score: 85, weight: "30%" },
  { dimension: "方法论审计", score: 82, weight: "15%" },
  { dimension: "质量门槛", score: 87, weight: "10%" },
  { dimension: "目录结构", score: 95, weight: "5%" },
];

const MOCK_SKILLS = [
  { name: "lute-skills-creator", score: 94, issues: 0 },
  { name: "cbec-customer-voice-analyzer", score: 91, issues: 0 },
  { name: "da-ecom-insights", score: 88, issues: 1 },
  { name: "scm-inventory-forecaster", score: 86, issues: 2 },
  { name: "so-amazon-ppc-analyzer", score: 83, issues: 3 },
  { name: "kee-semantic-document-chunker", score: 79, issues: 4 },
  { name: "ecom-csv-processor", score: 76, issues: 5 },
  { name: "pp-product-research-matrix", score: 85, issues: 2 },
];

export default function Diagnostic() {
  const locale = useLocale();
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    api
      .getHomeStats()
      .then((r) => {
        setStats(r.data);
        setLoading(false);
      })
      .catch(() => {
        setError(true);
        setLoading(false);
      });
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>诊断中心</h1>
        <p className="lead">基于 Universal Skill Schema 六维度评估体系的质量健康检查。</p>
        <p className="source-note">
          数据边界：总 Skills 来自实时索引；六维雷达、告警分级与关注列表为本地评估模型基线。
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
          <h2>无法连接诊断服务</h2>
          <p>请确认后端服务已启动 (http://localhost:8000)</p>
        </div>
      ) : stats ? (
        <div className="stats-row">
          <div className="stat-card">
            <div className="val tabular-nums">{stats.total_skills}</div>
            <div className="label">受控总 Skills</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">87.3</div>
            <div className="label">六维评估均分</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">72</div>
            <div className="label">达标 Skills (≥ 85 分)</div>
          </div>
          <div className="stat-card">
            <div className="val tabular-nums">0 / 12 / 11</div>
            <div className="label">Error / Warning / Info</div>
          </div>
        </div>
      ) : null}

      <div className="detail-grid">
        <section className="detail-section">
          <div className="section-title-row">
            <h2>六维质量评估模型</h2>
            <span className="tag">评估基线</span>
          </div>
          <div className="chart-box-tall">
            <ResponsiveContainer>
              <RadarChart data={RADAR_DATA}>
                <PolarGrid stroke="rgba(11, 25, 20, 0.12)" />
                <PolarAngleAxis dataKey="dimension" tick={{ fontSize: 11, fill: "#263B32" }} />
                <PolarRadiusAxis angle={30} domain={[0, 100]} tick={{ fontSize: 10, fill: "#526B60" }} />
                <Radar
                  dataKey="score"
                  stroke="#0D6E4F"
                  strokeWidth={2}
                  fill="#0D6E4F"
                  fillOpacity={0.2}
                  animationDuration={600}
                />
              </RadarChart>
            </ResponsiveContainer>
          </div>
          <div className="radar-weight-strip">
            {RADAR_DATA.map((d) => (
              <span key={d.dimension} className="tag tabular-nums">
                {d.dimension} · {d.weight}
              </span>
            ))}
          </div>
        </section>

        <section className="detail-section">
          <div className="section-title-row">
            <h2>评估得分与待优化队列</h2>
            <span className="tag">按得分排序</span>
          </div>
          <div className="data-table-wrap">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Skill 标识符</th>
                  <th className="num-col">综合评分</th>
                  <th className="num-col">告警项</th>
                  <th className="act-col">操作</th>
                </tr>
              </thead>
              <tbody>
                {MOCK_SKILLS.map((s) => (
                  <tr key={s.name}>
                    <td className="mono-id">{s.name}</td>
                    <td className="num-col tabular-nums">
                      <span
                        className={`score-pill ${
                          s.score >= 85 ? "pass" : s.score >= 75 ? "warn" : "fail"
                        }`}
                      >
                        {s.score}
                      </span>
                    </td>
                    <td className="num-col tabular-nums">{s.issues}</td>
                    <td className="act-col">
                      <Link href={withLocale(locale, `/catalog/${s.name}`)} className="link-arrow-sm">
                        查看 <ArrowRight size={12} />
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
          <h2>全库质量梯队分布</h2>
          <span className="tabular-nums">准入红线：Score ≥ 85 且 Zero Error</span>
        </div>
        <div className="segmented-meter" aria-label="评分分布比例条">
          <div className="meter-seg pass" style={{ flex: 72 }} />
          <div className="meter-seg warn" style={{ flex: 8 }} />
          <div className="meter-seg fail" style={{ flex: 2 }} />
        </div>
        <div className="meter-legend">
          <span className="meter-legend-item">
            <span className="domain-dot" style={{ background: "var(--signal-green)" }} />
            优秀准入 (≥ 85 分): <strong className="tabular-nums">72 个 (88.9%)</strong>
          </span>
          <span className="meter-legend-item">
            <span className="domain-dot" style={{ background: "var(--brass-gold)" }} />
            待复核优化 (70–84 分): <strong className="tabular-nums">8 个 (9.9%)</strong>
          </span>
          <span className="meter-legend-item">
            <span className="domain-dot" style={{ background: "var(--customs-red)" }} />
            阻断重构 (&lt; 70 分): <strong className="tabular-nums">1 个 (1.2%)</strong>
          </span>
        </div>
      </section>
    </>
  );
}
