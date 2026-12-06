"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import {
  ArrowLeft,
  ArrowRight,
  Check,
  CheckCircle2,
  Copy,
  Download,
  GitBranch,
  Layers3,
  Link2,
  PackageCheck,
  Play,
  Store,
  Workflow,
} from "lucide-react";
import { api } from "@/lib/api";
import { Skill } from "@/lib/types";
import { DOMAIN_COLORS, COMPLEXITY_LABELS, TECH_TYPE_LABELS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";
import { normalizeCompatibility } from "@/lib/skill-format";

export default function SkillDetail() {
  const params = useParams();
  const locale = useLocale();
  const name = params.name as string;
  const [skill, setSkill] = useState<Skill | null>(null);
  const [loading, setLoading] = useState(true);
  const [copiedUrl, setCopiedUrl] = useState(false);

  const handleCopyMdUrl = async () => {
    try {
      await navigator.clipboard.writeText(api.marketSkillMdUrl(name));
      setCopiedUrl(true);
      setTimeout(() => setCopiedUrl(false), 2000);
    } catch {
      setCopiedUrl(false);
    }
  };

  useEffect(() => {
    async function load() {
      try {
        const s = await api.getSkill(name);
        setSkill(s.data);
      } catch (e) {
        console.error(e);
      } finally {
        setLoading(false);
      }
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
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="skeleton" style={{ height: 120 }} />
          ))}
        </div>
      </div>
    );
  }

  if (!skill) {
    return (
      <div className="empty-state">
        <h2>Skill 未找到</h2>
        <p>"{name}" 不在当前注册目录中。</p>
        <div className="error-state-actions">
          <Link href={withLocale(locale, "/catalog")} className="btn-primary">
            返回业务场景
          </Link>
        </div>
      </div>
    );
  }

  const domainColor = DOMAIN_COLORS[skill.business_domain] || "var(--accent)";
  const compatibilityItems = normalizeCompatibility(skill.compatibility);
  const nativeCount = compatibilityItems.filter((item) => item.mode === "native").length;
  const detailSections = [
    { title: "核心能力说明", body: skill.core_function || skill.description },
    { title: "适用业务场景", body: skill.ecommerce_scenarios || skill.use_cases },
    { title: "上游与运行依赖", body: skill.dependencies },
  ].filter((section) => section.body);

  return (
    <div>
      <div className="detail-header">
        <Link href={withLocale(locale, "/catalog")} className="back-link">
          <ArrowLeft size={14} />返回业务场景
        </Link>
      </div>

      <section className="skill-detail-hero">
        <div className="skill-detail-main">
          <div className="skill-spec-strip">
            <span className="skill-domain-indicator">
              <span className="domain-dot" style={{ background: domainColor }} />
              {skill.business_domain}
            </span>
            <span className="spec-divider" />
            <span>{TECH_TYPE_LABELS[skill.tech_type] || skill.tech_type}</span>
            <span className="spec-divider" />
            <span>复杂度: {COMPLEXITY_LABELS[skill.complexity] || skill.complexity}</span>
            <span className="spec-divider" />
            <span className="tabular-nums">关联节点: {skill.related_skills?.length || 0}</span>
          </div>
          <h1 className="mono-id">{skill.name}</h1>
          <p>{skill.description}</p>
        </div>
        <aside className="skill-call-card">
          <h2>
            <Play size={14} />Sanbao 分发与调用指引
          </h2>
          <p>{skill.quick_tip || "从业务目标或数据上下文中触发该 Skill。"}</p>
          <div className="skill-call-stats">
            <span className="tabular-nums">
              <GitBranch size={14} />关联 {skill.related_skills?.length || 0} 个
            </span>
            <span className="tabular-nums">
              <PackageCheck size={14} />原生兼容 {nativeCount} 个
            </span>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 12 }}>
            <a href={api.marketSkillBundleUrl(skill.name)} download className="btn-primary btn-sm">
              <Download size={13} />下载 Sanbao 合规包
            </a>
            <button type="button" onClick={handleCopyMdUrl} className="btn-secondary btn-sm">
              {copiedUrl ? <Check size={13} /> : <Copy size={13} />}
              {copiedUrl ? "已复制源地址" : "复制 SKILL.md 链接"}
            </button>
          </div>
        </aside>
      </section>

      <div className="detail-grid">
        {detailSections.map((section) => (
          <div key={section.title} className="detail-section">
            <h2>{section.title}</h2>
            <p>{section.body}</p>
          </div>
        ))}
        {(skill.input || skill.output) && (
          <div className="detail-section skill-io-section">
            <h2>
              <Layers3 size={14} />输入 / 输出契约
            </h2>
            <div className="skill-io-list">
              {skill.input && (
                <div className="skill-io-row">
                  <span className="io-label">输入 (Input)</span>
                  <p>{skill.input}</p>
                </div>
              )}
              {skill.output && (
                <div className="skill-io-row">
                  <span className="io-label">输出 (Output)</span>
                  <p>{skill.output}</p>
                </div>
              )}
            </div>
          </div>
        )}
        {compatibilityItems.length > 0 && (
          <div className="detail-section skill-compat-section">
            <h2>
              <CheckCircle2 size={14} />跨模型运行时兼容性
            </h2>
            <div className="compat-grid">
              {compatibilityItems.map((item) => (
                <span key={`${item.name}-${item.mode}`} className={item.mode}>
                  {item.name}
                  <small>{item.mode === "native" ? "原生支持" : "转换桥接"}</small>
                </span>
              ))}
            </div>
          </div>
        )}
      </div>

      {skill.related_skills && skill.related_skills.length > 0 && (
        <section className="related-skill-section">
          <div className="section-title-row">
            <h2>
              <Link2 size={15} />上下游关联 Skill
            </h2>
            <span className="tabular-nums">{skill.related_skills.length} 个相邻节点</span>
          </div>
          <div className="related-skill-grid">
            {skill.related_skills.map((rs) => (
              <Link key={rs} href={withLocale(locale, `/catalog/${rs}`)} className="related-skill-card">
                <strong className="mono-id">{rs}</strong>
                <ArrowRight size={14} />
              </Link>
            ))}
          </div>
        </section>
      )}

      <div className="detail-footer-actions">
        <Link href={withLocale(locale, `/market?search=${encodeURIComponent(skill.name)}`)} className="btn-primary">
          <Store size={15} />在 Sanbao 市场查看
        </Link>
        <Link href={withLocale(locale, "/workflows")} className="btn-secondary">
          <Workflow size={15} />在业务连廊中查看
        </Link>
        <Link href={withLocale(locale, "/catalog")} className="btn-secondary">
          返回业务场景
        </Link>
      </div>
    </div>
  );
}
