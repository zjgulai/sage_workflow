"use client";
import { useState, useEffect } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowLeft, CheckCircle2, Download, PackagePlus, ShieldAlert, Star, UploadCloud } from "lucide-react";
import { api } from "@/lib/api";
import { DOMAIN_COLORS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";

interface MarketSkill {
  id: string;
  name: string;
  version: string;
  author: string;
  description: string;
  domain: string;
  downloads: number;
  rating: number;
  published_at: string;
}

export default function MarketPage() {
  const locale = useLocale();
  const [skills, setSkills] = useState<MarketSkill[]>([]);
  const [loading, setLoading] = useState(true);
  const [installing, setInstalling] = useState<string | null>(null);
  const [notice, setNotice] = useState<{ type: "success" | "error"; text: string } | null>(null);

  useEffect(() => {
    api
      .getMarketSkills()
      .then((d) => {
        setSkills((d.data || []) as MarketSkill[]);
        setLoading(false);
      })
      .catch(() => setLoading(false));
  }, []);

  const handleInstall = async (skill: MarketSkill) => {
    setInstalling(skill.id);
    setNotice(null);
    try {
      await api.installSkill(skill.id);
      setNotice({ type: "success", text: `${skill.name} 已安装到本地 skills 目录。` });
    } catch {
      setNotice({ type: "error", text: "安装失败，请检查后端服务和本地写入权限。" });
    } finally {
      setInstalling(null);
    }
  };

  return (
    <div>
      <div className="page-header">
        <h1>Skill 市场</h1>
        <p className="lead">浏览市场分发包并按需安装至本地目录，每次安装均经受控文件写入校验。</p>
        <p className="source-note">
          边界说明：当前市场列表为后端内置分发清单；公开提交入口需通过 Schema 与安全门禁审核。
        </p>
      </div>

      <div className="market-action-panel">
        <div>
          <h2>
            <UploadCloud size={15} />发布 Skill 包
          </h2>
          <p>上架前须通过 Universal Skill Schema 校验、CSO 触发评估（Score ≥ 85）与脚本安全审计。</p>
        </div>
        <div className="market-actions">
          <button type="button" className="btn-primary" disabled title="发布审核流程尚未开放">
            <PackagePlus size={15} />提交审核
          </button>
          <Link href={withLocale(locale, "/catalog")} className="btn-secondary">
            <ArrowLeft size={15} />返回业务场景
          </Link>
        </div>
      </div>

      {notice && (
        <div className={`market-notice ${notice.type}`}>
          {notice.type === "success" ? <CheckCircle2 size={16} /> : <ShieldAlert size={16} />}
          {notice.text}
        </div>
      )}

      {loading ? (
        <div className="skill-grid">
          {[1, 2, 3, 4, 5, 6].map((i) => (
            <div key={i} className="skeleton" style={{ height: 168 }} />
          ))}
        </div>
      ) : skills.length === 0 ? (
        <div className="empty-state">
          <h2>市场暂无可用 Skill</h2>
          <p>当前没有可安装的市场样例。</p>
        </div>
      ) : (
        <div className="skill-grid">
          {skills.map((s) => (
            <div key={s.id} className="skill-card market-skill-card">
              <div className="skill-card-meta-top">
                <span className="skill-domain-indicator">
                  <span
                    className="domain-dot"
                    style={{ background: DOMAIN_COLORS[s.domain] || "var(--accent)" }}
                  />
                  {s.domain}
                </span>
                <span className="mono-tag">v{s.version}</span>
              </div>
              <h3 className="mono-id">{s.name}</h3>
              <p className="desc">{s.description}</p>
              <div className="market-meta-row tabular-nums">
                <span>作者: {s.author}</span>
                <span className="market-rating">
                  <Star size={12} />
                  {s.rating.toFixed(1)}
                </span>
                <span className="market-downloads">
                  <Download size={12} />
                  {s.downloads}
                </span>
              </div>
              <div className="footer">
                <span className="skill-foot-meta tabular-nums">{s.published_at}</span>
                <button
                  type="button"
                  onClick={() => handleInstall(s)}
                  disabled={installing === s.id}
                  className="btn-primary btn-sm"
                >
                  <PackagePlus size={13} />
                  {installing === s.id ? "安装中..." : "本地安装"}
                </button>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
