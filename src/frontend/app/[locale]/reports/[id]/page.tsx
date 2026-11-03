"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowLeft, Download, Printer } from "lucide-react";
import { api } from "@/lib/api";
import { ReportData } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

const VERDICT_LABEL: Record<string, string> = {
  go: "GO · 准予推进",
  hold: "HOLD · 暂缓复核",
  no_go: "NO-GO · 建议终止",
};

export default function ReportDetail() {
  const params = useParams();
  const locale = useLocale();
  const id = params.id as string;
  const [report, setReport] = useState<ReportData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);
  const [downloading, setDownloading] = useState(false);

  useEffect(() => {
    api
      .getReport(id)
      .then((r) => {
        setReport(r.data);
        setLoading(false);
      })
      .catch(() => {
        setError(true);
        setLoading(false);
      });
  }, [id]);

  if (loading) {
    return (
      <div>
        <div className="skeleton" style={{ height: 40, width: "60%", marginBottom: 12 }} />
        <div className="skeleton" style={{ height: 140, marginBottom: 16 }} />
        <div className="skeleton" style={{ height: 200 }} />
      </div>
    );
  }

  if (error || !report) {
    return (
      <div className="empty-state">
        <h2>{error ? "无法加载报告" : "报告未找到"}</h2>
        <p>请确认报告 ID 是否正确，或返回执行工作台重试。</p>
      </div>
    );
  }

  const handleDownloadPdf = async () => {
    setDownloading(true);
    try {
      const blob = await api.downloadReportPdf(id);
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = `lute-report-${id}.pdf`;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      URL.revokeObjectURL(url);
    } finally {
      setDownloading(false);
    }
  };

  return (
    <div>
      <div className="detail-header report-top-bar">
        <div>
          <Link href={withLocale(locale, "/run")} className="back-link">
            <ArrowLeft size={14} />返回执行工作台
          </Link>
          <h1>{report.title}</h1>
          <p className="report-timestamp tabular-nums">
            生成时间: {new Date(report.created_at).toLocaleString("zh-CN")} · 报告 ID: <span className="mono-id">{id}</span>
          </p>
        </div>
        <div className="report-top-actions">
          <button
            type="button"
            onClick={handleDownloadPdf}
            disabled={downloading}
            className="btn-primary"
          >
            <Download size={15} />
            {downloading ? "生成 PDF 中..." : "下载 PDF 报告"}
          </button>
          <button type="button" onClick={() => window.print()} className="btn-secondary">
            <Printer size={15} />打印报告
          </button>
        </div>
      </div>

      <section className="verdict-banner">
        <div className="verdict-banner-head">
          <span className={`verdict-stamp ${report.verdict}`}>
            {VERDICT_LABEL[report.verdict] || report.verdict}
          </span>
          <div className="verdict-score-box">
            <span>综合健康评分</span>
            <strong className="tabular-nums">{report.score}</strong>
          </div>
        </div>
        <p className="verdict-summary">{report.summary}</p>
      </section>

      <div className="detail-grid">
        <section className="detail-section">
          <div className="section-title-row">
            <h2>行动队列 (Action Queue)</h2>
            <span className="tabular-nums">{report.actions.length} 项</span>
          </div>
          {report.actions.length === 0 ? (
            <p className="text-muted">暂无行动项</p>
          ) : (
            <div className="report-action-list">
              {report.actions.map((a, i) => (
                <div key={i} className="report-action-row">
                  <span className={`status-dot ${a.status}`} />
                  <div className="report-action-main">
                    <strong>{a.action}</strong>
                    <span className="mono-id">{a.skill}</span>
                  </div>
                  <span className="tag">{a.status}</span>
                </div>
              ))}
            </div>
          )}
        </section>

        <section className="detail-section">
          <div className="section-title-row">
            <h2>支撑证据链 (Evidence Ledger)</h2>
            <span className="tabular-nums">{Object.keys(report.evidence).length} 项字段</span>
          </div>
          {Object.keys(report.evidence).length === 0 ? (
            <p className="text-muted">暂无证据数据</p>
          ) : (
            <div className="report-evidence-table">
              {Object.entries(report.evidence)
                .slice(0, 12)
                .map(([key, val]) => (
                  <div key={key} className="report-evidence-row">
                    <span className="mono-id">{key}</span>
                    <p>{typeof val === "object" ? JSON.stringify(val) : String(val)}</p>
                  </div>
                ))}
            </div>
          )}
        </section>
      </div>

      <section className="detail-section" style={{ marginTop: 18 }}>
        <div className="section-title-row">
          <h2>后续行动建议 (Next Recommendations)</h2>
          <span className="tabular-nums">{report.next_recommendations.length} 条建议</span>
        </div>
        {report.next_recommendations.length === 0 ? (
          <p className="text-muted">暂无后续建议</p>
        ) : (
          <ol className="report-rec-list">
            {report.next_recommendations.map((r, i) => (
              <li key={i}>{r}</li>
            ))}
          </ol>
        )}
      </section>
    </div>
  );
}
