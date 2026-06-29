"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { api } from "@/lib/api";
import { ReportData } from "@/lib/types";

const VERDICT_LABEL: Record<string, string> = { go: "GO", hold: "HOLD", no_go: "NO-GO" };
const VERDICT_BG: Record<string, string> = {
  go: "#059669",
  hold: "#D97706",
  no_go: "#DC2626",
};

function ScoreBadge({ score }: { score: number }) {
  const color = score >= 75 ? "var(--signal-green)" : score >= 50 ? "var(--brass-gold)" : "var(--customs-red)";
  return (
    <span
      style={{
        display: "inline-flex",
        alignItems: "center",
        justifyContent: "center",
        width: 48,
        height: 48,
        borderRadius: "var(--r-full)",
        background: color + "15",
        color,
        fontWeight: 900,
        fontSize: 20,
        lineHeight: 1,
      }}
    >
      {score}
    </span>
  );
}

function ActionDot({ status }: { status: string }) {
  const dotColor =
    status === "completed" ? "var(--signal-green)"
      : status === "failed" ? "var(--customs-red)"
      : "var(--storm-gray)";
  return (
    <span
      style={{
        display: "inline-block",
        width: 8,
        height: 8,
        borderRadius: "var(--r-full)",
        background: dotColor,
        marginRight: 8,
        flexShrink: 0,
      }}
    />
  );
}

export default function ReportDetail() {
  const params = useParams();
  const id = params.id as string;
  const [report, setReport] = useState<ReportData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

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
        <h3>{error ? "无法加载报告" : "报告未找到"}</h3>
        <p>请确认报告 ID 是否正确，或返回重试。</p>
      </div>
    );
  }

  return (
    <div>
      <div className="detail-header">
        <Link href="/run" className="back-link">
          ← 返回执行工作台
        </Link>
        <h1 style={{ fontSize: 28, fontWeight: 900, letterSpacing: "-.02em", marginTop: 4 }}>
          {report.title}
        </h1>
        <p style={{ fontSize: 13, color: "var(--muted)", marginTop: 4 }}>
          生成时间: {new Date(report.created_at).toLocaleString("zh-CN")}
        </p>
      </div>

      {/* Executive Verdict */}
      <div className="detail-section" style={{ marginBottom: 18 }}>
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            marginBottom: 14,
          }}
        >
          <div
            style={{
              display: "inline-flex",
              alignItems: "center",
              gap: 10,
              padding: "6px 16px",
              borderRadius: "var(--r-xl)",
              background: VERDICT_BG[report.verdict] + "15",
              border: `2px solid ${VERDICT_BG[report.verdict]}`,
            }}
          >
            <span
              style={{
                fontWeight: 900,
                fontSize: 22,
                letterSpacing: "1px",
                color: VERDICT_BG[report.verdict],
              }}
            >
              {VERDICT_LABEL[report.verdict]}
            </span>
          </div>
          <ScoreBadge score={report.score} />
        </div>
        <p style={{ fontSize: 14, color: "var(--ink-2)", lineHeight: 1.7, whiteSpace: "pre-wrap" }}>
          {report.summary}
        </p>
      </div>

      {/* Action Queue + Evidence */}
      <div className="detail-grid">
        <div className="detail-section">
          <h3>Action Queue ({report.actions.length})</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {report.actions.length === 0 && (
              <p style={{ color: "var(--muted)", fontSize: 13 }}>暂无 Action</p>
            )}
            {report.actions.map((a, i) => (
              <div
                key={i}
                style={{
                  display: "flex",
                  alignItems: "flex-start",
                  padding: "8px 10px",
                  background: "var(--bg)",
                  borderRadius: "var(--r-md)",
                  border: "1px solid var(--line)",
                }}
              >
                <ActionDot status={a.status} />
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: 13 }}>{a.action}</div>
                  <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 2 }}>
                    Skill: {a.skill}
                  </div>
                </div>
                <span className="tag">{a.status}</span>
              </div>
            ))}
          </div>
        </div>

        <div className="detail-section">
          <h3>Evidence</h3>
          {Object.keys(report.evidence).length === 0 ? (
            <p style={{ color: "var(--muted)", fontSize: 13 }}>暂无证据数据</p>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
              {Object.entries(report.evidence).slice(0, 12).map(([key, val]) => (
                <div
                  key={key}
                  style={{
                    display: "flex",
                    gap: 8,
                    padding: "4px 0",
                    fontSize: 13,
                    borderBottom: "1px solid var(--line)",
                  }}
                >
                  <span style={{ fontWeight: 600, color: "var(--ink)", minWidth: 100, flexShrink: 0 }}>
                    {key}
                  </span>
                  <span style={{ color: "var(--ink-2)", wordBreak: "break-word" }}>
                    {typeof val === "object" ? JSON.stringify(val) : String(val)}
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Next Recommendations */}
      <div className="detail-section" style={{ marginTop: 18 }}>
        <h3>Next Recommendations</h3>
        {report.next_recommendations.length === 0 ? (
          <p style={{ color: "var(--muted)", fontSize: 13 }}>暂无建议</p>
        ) : (
          <ul style={{ listStyle: "none", padding: 0 }}>
            {report.next_recommendations.map((r, i) => (
              <li
                key={i}
                style={{
                  padding: "6px 0 6px 16px",
                  position: "relative",
                  fontSize: 13,
                  color: "var(--ink-2)",
                  lineHeight: 1.6,
                }}
              >
                <span
                  style={{
                    position: "absolute",
                    left: 0,
                    top: 8,
                    color: "var(--accent)",
                    fontWeight: 900,
                  }}
                >
                  &bull;
                </span>
                {r}
              </li>
            ))}
          </ul>
        )}
      </div>

      {/* Download & Print Buttons */}
      <div
        style={{
          display: "flex",
          alignItems: "center",
          gap: 10,
          marginTop: 24,
          paddingTop: 20,
          borderTop: "1px solid var(--line)",
        }}
      >
        <a
          href={`${process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000"}/api/reports/${id}/pdf`}
          target="_blank"
          rel="noopener"
          className="btn-primary"
          style={{ display: "inline-flex", alignItems: "center", gap: 6 }}
        >
          📥 下载 PDF 报告
        </a>
        <button
          onClick={() => window.print()}
          className="btn-secondary"
          style={{ display: "inline-flex", alignItems: "center", gap: 6 }}
        >
          🖨️ 打印报告
        </button>
      </div>
    </div>
  );
}
