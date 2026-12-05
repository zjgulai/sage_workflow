"use client";
import { useEffect, useState } from "react";
import { Download, Package, X } from "lucide-react";
import { api } from "@/lib/api";
import { XpertSkillDetail } from "@/lib/types";

type Tab = "overview" | "prompt" | "rubric" | "golden" | "task" | "assets";

const TABS: { key: Tab; label: string }[] = [
  { key: "overview", label: "概览" },
  { key: "prompt", label: "提示词" },
  { key: "rubric", label: "评分标准" },
  { key: "golden", label: "参考答案" },
  { key: "task", label: "任务档案" },
  { key: "assets", label: "资产与安装" },
];

function fmtSize(n: number) {
  if (n > 1024 * 1024) return `${(n / 1024 / 1024).toFixed(1)} MB`;
  if (n > 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${n} B`;
}

function Pre({ text }: { text: string }) {
  return <pre className="xs-pre">{text || "（无内容）"}</pre>;
}

export default function XpertSkillDrawer({ tid, onClose }: { tid: string; onClose: () => void }) {
  const [detail, setDetail] = useState<XpertSkillDetail | null>(null);
  const [failed, setFailed] = useState(false);
  const [tab, setTab] = useState<Tab>("overview");

  useEffect(() => {
    setDetail(null);
    setFailed(false);
    setTab("overview");
    api.getXpertSkill(tid).then(setDetail).catch(() => setFailed(true));
  }, [tid]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  const meta = (detail?.meta ?? {}) as Record<string, unknown>;
  const experts = Array.isArray(meta.experts) ? (meta.experts as string[]) : [];

  return (
    <div className="xs-backdrop" onClick={onClose}>
      <aside className="xs-drawer" onClick={(e) => e.stopPropagation()}>
        <header className="xs-head">
          <div className="xs-head-main">
            <div className="xs-head-title">
              {detail ? String(detail.meta["三级skill"] || detail.name) : `xpert-${tid}`}
            </div>
            <div className="xs-head-sub">
              {detail ? `${detail.meta["二级skill"] ?? ""} · ` : ""}
              <code>{tid}</code>
              {experts.length > 0 && <span className="xs-experts">隶属 {experts.join(" / ")}</span>}
            </div>
          </div>
          <div className="xs-head-actions">
            {detail && (
              <a className="xs-download" href={api.xpertSkillBundleUrl(tid)} download>
                <Download size={14} /> 下载包
              </a>
            )}
            <button type="button" className="xs-close" onClick={onClose} aria-label="关闭">
              <X size={18} />
            </button>
          </div>
        </header>

        <nav className="xs-tabs">
          {TABS.map((t) => (
            <button
              key={t.key}
              type="button"
              className={`xs-tab ${tab === t.key ? "active" : ""}`}
              onClick={() => setTab(t.key)}
            >
              {t.label}
            </button>
          ))}
        </nav>

        <div className="xs-body">
          {!detail && !failed && <div className="xs-loading">加载中…</div>}
          {failed && <div className="xs-loading">加载失败，请重试。</div>}
          {detail && tab === "overview" && (
            <div className="xs-overview">
              <dl className="xs-meta">
                {(
                  [
                    ["二级工作流", meta["二级skill"]],
                    ["三级任务", meta["三级skill"]],
                    ["对应岗位", meta["对应岗位"]],
                    ["难度", meta["难度"]],
                    ["状态", meta["status"]],
                    ["是否联网", meta["是否需要联网"]],
                  ] as [string, unknown][]
                ).map(([k, v]) =>
                  v ? (
                    <div key={k} className="xs-meta-row">
                      <dt>{k}</dt>
                      <dd>{String(v)}</dd>
                    </div>
                  ) : null
                )}
              </dl>
              {meta["skill描述"] ? <p className="xs-desc">{String(meta["skill描述"])}</p> : null}
              <details className="xs-doubao">
                <summary>豆包实测结果</summary>
                <Pre text={detail.doubao} />
              </details>
            </div>
          )}
          {detail && tab === "prompt" && <Pre text={detail.prompt} />}
          {detail && tab === "rubric" && <Pre text={detail.rubric} />}
          {detail && tab === "golden" && <Pre text={detail.golden} />}
          {detail && tab === "task" && <Pre text={detail.task} />}
          {detail && tab === "assets" && (
            <div className="xs-assets">
              <div className="xs-install">
                <Package size={15} />
                <div>
                  <div className="xs-install-title">安装与复用</div>
                  <code className="xs-install-cmd">
                    cp -r xpert-skills/{tid} ~/.agents/skills/
                  </code>
                  <div className="xs-install-hint">
                    或下载 bundle.zip 解压到任意 Agent 的 skills 目录；检索清单见 xpert-skills/index.json
                  </div>
                </div>
              </div>
              <div className="xs-asset-group-title">输入附件（{detail.assets.filter((a) => a.group === "inputs").length}）</div>
              {detail.assets
                .filter((a) => a.group === "inputs")
                .map((a) => (
                  <div key={a.name} className="xs-asset-row">
                    <span>{a.name}</span>
                    <span className="xs-asset-size">{fmtSize(a.size)}</span>
                  </div>
                ))}
              <div className="xs-asset-group-title">交付物样例（{detail.assets.filter((a) => a.group === "deliverables").length}）</div>
              {detail.assets
                .filter((a) => a.group === "deliverables")
                .map((a) => (
                  <div key={a.name} className="xs-asset-row">
                    <span>{a.name}</span>
                    <span className="xs-asset-size">{fmtSize(a.size)}</span>
                  </div>
                ))}
            </div>
          )}
        </div>
      </aside>
    </div>
  );
}
