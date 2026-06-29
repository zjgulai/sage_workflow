"use client";
import { useState, useEffect } from "react";
import Link from "next/link";
import { api } from "@/lib/api";
import { HomeStats } from "@/lib/types";
import {
  RadarChart, PolarGrid, PolarAngleAxis, PolarRadiusAxis,
  Radar, ResponsiveContainer,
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
  const [stats, setStats] = useState<HomeStats | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    api.getHomeStats()
      .then(r => { setStats(r.data); setLoading(false); })
      .catch(() => { setError(true); setLoading(false); });
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>诊断中心</h1>
        <p className="lead">基于六维度评估体系的质量健康检查</p>
      </div>

      {/* Stat Cards */}
      {loading ? (
        <div className="stats-row">
          {[1, 2, 3, 4].map(i => (
            <div key={i} className="skeleton" style={{ height: 88 }} />
          ))}
        </div>
      ) : error ? (
        <div className="stats-row">
          <div className="stat-card">
            <div className="val" style={{ fontSize: 18, color: "var(--customs-red)" }}>无法加载</div>
            <div className="label">请确认后端已启动</div>
          </div>
        </div>
      ) : stats ? (
        <div className="stats-row">
          <div className="stat-card">
            <div className="val">{stats.total_skills}</div>
            <div className="label">总 Skills</div>
          </div>
          <div className="stat-card">
            <div className="val">87.3</div>
            <div className="label">平均分</div>
          </div>
          <div className="stat-card">
            <div className="val">72</div>
            <div className="label">≥ 85 分</div>
          </div>
          <div className="stat-card">
            <div className="val">0</div>
            <div className="label">问题数</div>
          </div>
        </div>
      ) : null}

      {/* Issue Summary */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 14, marginBottom: 28 }}>
        <div className="detail-section" style={{ borderLeft: "4px solid var(--customs-red)" }}>
          <div style={{ fontSize: 28, fontWeight: 900, color: "var(--customs-red)" }}>0</div>
          <div style={{ fontSize: 13, color: "var(--muted)", marginTop: 2 }}>Error</div>
        </div>
        <div className="detail-section" style={{ borderLeft: "4px solid var(--brass-gold)" }}>
          <div style={{ fontSize: 28, fontWeight: 900, color: "var(--brass-gold)" }}>12</div>
          <div style={{ fontSize: 13, color: "var(--muted)", marginTop: 2 }}>Warning</div>
        </div>
        <div className="detail-section" style={{ borderLeft: "4px solid var(--route-cyan)" }}>
          <div style={{ fontSize: 28, fontWeight: 900, color: "var(--route-cyan)" }}>11</div>
          <div style={{ fontSize: 13, color: "var(--muted)", marginTop: 2 }}>Info</div>
        </div>
      </div>

      {/* Radar + Skill Table */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 28 }}>
        {/* Radar */}
        <div className="detail-section">
          <h3>六维评估雷达</h3>
          <div style={{ width: "100%", height: 360 }}>
            <ResponsiveContainer>
              <RadarChart data={RADAR_DATA}>
                <PolarGrid />
                <PolarAngleAxis dataKey="dimension" tick={{ fontSize: 11 }} />
                <PolarRadiusAxis angle={30} domain={[0, 100]} tick={{ fontSize: 10 }} />
                <Radar
                  dataKey="score"
                  stroke="#1E40AF"
                  fill="#1E40AF"
                  fillOpacity={0.2}
                  animationDuration={800}
                />
              </RadarChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 8, justifyContent: "center" }}>
            {RADAR_DATA.map(d => (
              <span key={d.dimension} className="tag" style={{ fontSize: 10 }}>
                {d.dimension}({d.weight})
              </span>
            ))}
          </div>
        </div>

        {/* Skill list */}
        <div className="detail-section" style={{ display: "flex", flexDirection: "column" }}>
          <h3>需要关注的 Skill</h3>
          <div style={{ flex: 1, overflow: "auto" }}>
            {MOCK_SKILLS.filter(s => s.issues > 0).length === 0 ? (
              <div className="empty-state" style={{ padding: "40px 0" }}>
                <h3>暂无需要关注的 Skill</h3>
                <p>所有 Skill 均通过质量检测</p>
              </div>
            ) : (
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead>
                  <tr style={{ borderBottom: "1px solid var(--line)", color: "var(--muted)" }}>
                    <th style={{ textAlign: "left", padding: "6px 8px", fontWeight: 600 }}>Skill 名</th>
                    <th style={{ textAlign: "center", padding: "6px 8px", fontWeight: 600 }}>评分</th>
                    <th style={{ textAlign: "center", padding: "6px 8px", fontWeight: 600 }}>问题数</th>
                    <th style={{ textAlign: "right", padding: "6px 8px", fontWeight: 600 }}>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {MOCK_SKILLS.map(s => (
                    <tr key={s.name} style={{ borderBottom: "1px solid var(--line)" }}>
                      <td style={{ padding: "8px", fontWeight: 600 }}>{s.name}</td>
                      <td style={{ padding: "8px", textAlign: "center" }}>
                        <span style={{
                          color: s.score >= 85 ? "var(--signal-green)" : s.score >= 70 ? "var(--brass-gold)" : "var(--customs-red)",
                          fontWeight: 700,
                        }}>
                          {s.score}
                        </span>
                      </td>
                      <td style={{ padding: "8px", textAlign: "center", color: s.issues > 0 ? "var(--customs-red)" : "var(--muted)" }}>
                        {s.issues}
                      </td>
                      <td style={{ padding: "8px", textAlign: "right" }}>
                        <Link
                          href={`/catalog/${s.name}`}
                          style={{
                            color: "var(--accent)", fontWeight: 600, fontSize: 11,
                            textDecoration: "none",
                          }}
                        >
                          查看 →
                        </Link>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </div>
      </div>

      {/* Score Distribution Summary */}
      <div className="detail-section">
        <h3>评分分布</h3>
        <div style={{ display: "flex", gap: 4, height: 32, borderRadius: "var(--r-sm)", overflow: "hidden" }}>
          <div style={{ flex: 3, background: "var(--signal-green)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700, color: "#fff" }}>
            ≥ 85: 72
          </div>
          <div style={{ flex: 1, background: "var(--brass-gold)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700, color: "#fff" }}>
            70-84: 8
          </div>
          <div style={{ flex: 0.1, background: "var(--customs-red)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700, color: "#fff" }}>
            &lt; 70: 1
          </div>
        </div>
      </div>
    </>
  );
}
