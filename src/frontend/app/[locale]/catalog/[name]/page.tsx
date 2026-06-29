"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { api } from "@/lib/api";
import { Skill } from "@/lib/types";
import { DOMAIN_COLORS, COMPLEXITY_LABELS } from "@/lib/constants";

export default function SkillDetail() {
  const params = useParams();
  const name = params.name as string;
  const [skill, setSkill] = useState<Skill | null>(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    async function load() {
      try {
        const s = await api.getSkill(name);
        setSkill(s.data);
      } catch (e) { console.error(e); }
      finally { setLoading(false); }
    }
    load();
  }, [name]);

  if (loading) {
    return (
      <div>
        <div className="skeleton" style={{ width: 120, height: 16, marginBottom: 20 }} />
        <div className="skeleton" style={{ width: "60%", height: 32, marginBottom: 8 }} />
        <div className="skeleton" style={{ width: "80%", height: 20, marginBottom: 24 }} />
        <div className="detail-grid">
          {[1, 2, 3, 4].map((i) => <div key={i} className="skeleton" style={{ height: 120 }} />)}
        </div>
      </div>
    );
  }

  if (!skill) {
    return (
      <div className="empty-state">
        <h3>Skill 未找到</h3>
        <p>"{name}" 不在当前生态中</p>
        <Link href="/catalog" className="btn-primary" style={{ marginTop: 12, display: "inline-block" }}>返回星链广场</Link>
      </div>
    );
  }

  const domainColor = DOMAIN_COLORS[skill.business_domain] || "#64748B";

  return (
    <div>
      <div className="detail-header">
        <Link href="/catalog" className="back-link">← 返回星链广场</Link>
        <h1 style={{ fontSize: 28, fontWeight: 900, letterSpacing: "-.02em", marginTop: 4 }}>{skill.name}</h1>
        <div className="detail-meta">
          <span className="tag" style={{ background: domainColor + "15", color: domainColor }}>{skill.business_domain}</span>
          <span className="tag">{skill.tech_type}</span>
          <span className="tag">{COMPLEXITY_LABELS[skill.complexity] || skill.complexity}</span>
          {skill.compatibility && Object.entries(skill.compatibility).map(([k, v]) => (
            <span key={k} className="tag" style={{ background: v === "native" ? "#ECFDF5" : "#FEF3C7", color: v === "native" ? "#059669" : "#B68A35" }}>
              {k} {v === "native" ? "✓" : "~"}
            </span>
          ))}
        </div>
        <p className="lead" style={{ maxWidth: 700, lineHeight: 1.8 }}>{skill.description}</p>
      </div>

      <div className="detail-grid">
        {skill.core_function && (
          <div className="detail-section">
            <h3>核心功能</h3>
            <p>{skill.core_function}</p>
          </div>
        )}
        {skill.quick_tip && (
          <div className="detail-section" style={{ background: "var(--accent-light)", borderColor: "rgba(30,64,175,0.2)" }}>
            <h3 style={{ color: "var(--accent)" }}>快速调用</h3>
            <p style={{ fontSize: 14, fontWeight: 600, color: "var(--ink)" }}>{skill.quick_tip}</p>
          </div>
        )}
        {skill.ecommerce_scenarios && (
          <div className="detail-section">
            <h3>业务场景</h3>
            <p>{skill.ecommerce_scenarios}</p>
          </div>
        )}
        {(skill.input || skill.output) && (
          <div className="detail-section">
            <h3>输入 / 输出</h3>
            {skill.input && <p style={{ marginBottom: 8 }}><strong>输入:</strong> {skill.input}</p>}
            {skill.output && <p><strong>输出:</strong> {skill.output}</p>}
          </div>
        )}
        {skill.use_cases && (
          <div className="detail-section">
            <h3>典型使用场景</h3>
            <p>{skill.use_cases}</p>
          </div>
        )}
        {skill.dependencies && (
          <div className="detail-section">
            <h3>依赖信息</h3>
            <p>{skill.dependencies}</p>
          </div>
        )}
      </div>

      {skill.related_skills && skill.related_skills.length > 0 && (
        <div style={{ marginTop: 20 }}>
          <h3 style={{ fontSize: 15, fontWeight: 800, marginBottom: 10 }}>关联 Skill</h3>
          <div className="skill-grid" style={{ gridTemplateColumns: "repeat(4,1fr)" }}>
            {skill.related_skills.map((rs) => (
              <Link key={rs} href={`/catalog/${rs}`} className="skill-card" style={{ padding: 12 }}>
                <h4 style={{ fontSize: 13 }}>{rs}</h4>
                <span style={{ fontSize: 12, color: "var(--accent)" }}>查看 →</span>
              </Link>
            ))}
          </div>
        </div>
      )}

      <div style={{ marginTop: 28, display: "flex", gap: 10 }}>
        <Link href="/workflows" className="btn-primary">在业务连廊中查看 →</Link>
        <Link href="/catalog" className="btn-secondary">返回星链广场</Link>
      </div>
    </div>
  );
}
