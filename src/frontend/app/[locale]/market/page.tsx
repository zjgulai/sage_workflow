"use client";
import { useState, useEffect } from "react";
import Link from "next/link";

interface MarketSkill {
  id: string; name: string; version: string; author: string;
  description: string; domain: string; downloads: number;
  rating: number; published_at: string;
}

const MARKET_API = "http://localhost:8000/api/market";

export default function MarketPage() {
  const [skills, setSkills] = useState<MarketSkill[]>([]);
  const [loading, setLoading] = useState(true);
  const [installing, setInstalling] = useState<string | null>(null);

  useEffect(() => {
    fetch(`${MARKET_API}/skills`).then(r => r.json()).then(d => {
      setSkills(d.data || []); setLoading(false);
    }).catch(() => setLoading(false));
  }, []);

  const handleInstall = async (skill: MarketSkill) => {
    setInstalling(skill.id);
    try {
      await fetch(`${MARKET_API}/install/${skill.id}`, { method: "POST" });
      alert(`${skill.name} 安装成功！`);
    } catch { alert("安装失败"); }
    finally { setInstalling(null); }
  };

  const renderStars = (r: number) => "★".repeat(Math.round(r)) + "☆".repeat(5 - Math.round(r));

  return (
    <div>
      <div className="page-header">
        <h1>Skill 市场</h1>
        <p className="lead">浏览和安装社区发布的 Agent Skill。每个 Skill 都经过安全审计后上架。</p>
      </div>
      <div style={{ display: "flex", gap: 12, marginBottom: 20 }}>
        <button className="btn-primary" style={{ fontSize: 13, padding: "8px 18px" }}>发布 Skill</button>
        <Link href="/catalog" className="btn-secondary" style={{ fontSize: 13 }}>返回星链广场</Link>
      </div>
      {loading ? (
        <div className="skill-grid">
          {[1,2,3,4,5].map(i => <div key={i} className="skeleton" style={{ height: 160 }} />)}
        </div>
      ) : skills.length === 0 ? (
        <div className="empty-state"><h3>市场暂无可用 Skill</h3><p>成为第一个发布者！</p></div>
      ) : (
        <div className="skill-grid">
          {skills.map(s => (
            <div key={s.id} className="skill-card">
              <div className="skill-card-header">
                <div className="skill-card-icon" style={{ background: "var(--accent)" }}>{s.name[0].toUpperCase()}</div>
                <div>
                  <h4>{s.name}</h4>
                  <span style={{ fontSize: 11, color: "var(--muted)" }}>v{s.version} · {s.author}</span>
                </div>
              </div>
              <p className="desc">{s.description}</p>
              <div style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 12 }}>
                <span className="tag">{s.domain}</span>
                <span style={{ color: "#D97706" }}>{renderStars(s.rating)}</span>
                <span style={{ color: "var(--muted)" }}>{s.downloads} 下载</span>
              </div>
              <div className="footer">
                <span style={{ fontSize: 11, color: "var(--muted)" }}>{s.published_at}</span>
                <button onClick={() => handleInstall(s)} disabled={installing === s.id}
                  className="btn-primary" style={{ fontSize: 12, padding: "5px 14px" }}>
                  {installing === s.id ? "安装中..." : "安装"}
                </button>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
