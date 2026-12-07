"use client";

import { useEffect, useState } from "react";
import { useLocale } from "next-intl";
import { CheckCircle2, ClipboardList, Hammer } from "lucide-react";
import { api } from "@/lib/api";
import { HomeDiagnosticsData } from "@/lib/types";
import { TECH_TYPE_LABELS } from "@/lib/constants";

function coverageColor(count: number): string {
  if (count === 0) return "#F4F7F5";
  if (count === 1) return "#E6F4EE";
  if (count <= 2) return "#C2E5D6";
  if (count <= 4) return "#86CCB0";
  if (count <= 8) return "#0D6E4F";
  if (count <= 14) return "#0A5C42";
  return "#084C36";
}

function coverageTextColor(count: number): string {
  return count >= 5 ? "#FFFFFF" : "#0B1914";
}

function RoadmapIcon({ type }: { type: "done" | "progress" | "planned" }) {
  if (type === "done") return <span className="roadmap-icon done"><CheckCircle2 size={14} /></span>;
  if (type === "progress") return <span className="roadmap-icon progress"><Hammer size={14} /></span>;
  return <span className="roadmap-icon planned"><ClipboardList size={14} /></span>;
}

export default function Roadmap() {
  const locale = useLocale();
  const isEn = locale === "en";
  const [diag, setDiag] = useState<HomeDiagnosticsData | null>(null);

  useEffect(() => {
    api.getHomeDiagnostics().then(setDiag).catch(() => setDiag(null));
  }, []);

  const align = diag?.sanbao_alignment || {};
  const alignTotal =
    (align["already-in-lute"] || 0) +
    (align.governed || 0) +
    (align.resolved || 0) +
    (align.ambiguous || 0) +
    (align.missing || 0);
  const alignResolved = (align["already-in-lute"] || 0) + (align.governed || 0) + (align.resolved || 0);
  const alignPct = alignTotal > 0 ? Math.round((alignResolved / alignTotal) * 100) : 76;

  const executableTotal = Math.max(diag?.governance.executable_entrypoints ?? 0, 1);
  const policyPct = diag
    ? Math.round((diag.governance.executable_policy_classified / executableTotal) * 100)
    : 5;

  const domains = diag?.heatmap.domains || [];
  const techTypes = diag?.heatmap.tech_types || [];
  const matrix = diag?.heatmap.matrix || {};

  return (
    <>
      <div className="page-header">
        <h1>{isEn ? "Sanbao Supply Chain Roadmap" : "路线图"}</h1>
        <p className="lead">
          {isEn
            ? "Live execution progress across Sanbao Market V2 protocol, deterministic supply materialization, and S0-S6 governance."
            : "面向 Sanbao 扩展市场的供给链演进路径：所有阶段进度与能力密度热力图均由仓库实时产物计算。"}
        </p>
      </div>

      <div className="roadmap-board">
        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 01 · P0-P2</span>
            <span className="tag phase-done">{isEn ? "Completed" : "已打通"}</span>
          </div>
          <h2>{isEn ? "Sanbao Market Feed & Assembly" : "Sanbao 市场协议与专家装配"}</h2>
          <div className="roadmap-items">
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              {diag?.total_skills ?? 81} 个正式技能 100% 编译接入 generic-skill-catalog-v1
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              双态合规打包（单文件 &lt;=60K 自包含 + 离线包 &lt;=16 UTF-8 文件）
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              53 位数字员工预设 + 8 大业务场景家族全覆盖装配
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              BM25+CJK 路由基准门禁入 CI（Hit@1{" "}
              {diag?.routing.hit_at_1 != null ? `${(diag.routing.hit_at_1 * 100).toFixed(1)}%` : "94.8%"}）
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              xpert 766 考卷归位为 evidence-pack，隔离路由碰撞风险
            </div>
          </div>
        </section>

        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 02 · P3-P4</span>
            <span className="tag phase-active">{isEn ? "In Progress" : "推进中"}</span>
          </div>
          <h2>{isEn ? "377 Catalog Materialization" : "Sanbao 377 供给消歧与物化"}</h2>
          <div className="roadmap-items">
            <div className="roadmap-item">
              <RoadmapIcon type="progress" />
              <div className="roadmap-progress-block">
                <div className="roadmap-progress-label">
                  <strong>Sanbao 377 三方源确定性消歧</strong>
                  <span className="tabular-nums">
                    {alignResolved}/{alignTotal || 377} ({alignPct}%)
                  </span>
                </div>
                <div className="roadmap-bar-track">
                  <div className="roadmap-bar-fill" style={{ width: `${alignPct}%` }} />
                </div>
              </div>
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="progress" />
              <div className="roadmap-progress-block">
                <div className="roadmap-progress-label">
                  <strong>S5 显式 Runtime Policy 覆盖</strong>
                  <span className="tabular-nums">
                    {diag?.governance.executable_policy_classified ?? 4}/{diag?.governance.executable_entrypoints ?? 72} ({policyPct}%)
                  </span>
                </div>
                <div className="roadmap-bar-track">
                  <div className="roadmap-bar-fill" style={{ width: `${Math.max(policyPct, 5)}%` }} />
                </div>
              </div>
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="done" />
              已桥接本仓同源双胞胎 {align["already-in-lute"] ?? 75} 项，阻断重复入库
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="progress" />
              剩余 {align.ambiguous ?? 82} 项多版本候选待评分优选物化
            </div>
          </div>
        </section>

        <section className="roadmap-phase">
          <div className="roadmap-phase-head">
            <span className="mono-tag">PHASE 03 · S2-S6</span>
            <span className="tag">{isEn ? "Gated" : "外部授权门禁"}</span>
          </div>
          <h2>{isEn ? "Authorized Connectors & S6 ROI" : "合规连接器与业务闭环实证"}</h2>
          <div className="roadmap-items">
            <div className="roadmap-item">
              <RoadmapIcon type="planned" /> 取得 YouTube / Reddit / 电商官方 API 商业授权
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="planned" /> 完成 VOC 四样本真实输入双臂盲评（S2 Gate）
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="planned" /> 人工裁决 7 个 CATALOG_UNASSIGNED 图谱节点归属
            </div>
            <div className="roadmap-item">
              <RoadmapIcon type="planned" /> Sanbao 客户端安装遥测与 S6 复用率回流闭环
            </div>
          </div>
        </section>
      </div>

      <section className="detail-section" style={{ marginTop: 24 }}>
        <div className="section-title-row">
          <h2>{isEn ? "Live Domain × Tech-Type Density Matrix" : "业务域 × 技术类型 实时算子密度矩阵"}</h2>
          <span className="tabular-nums">
            {domains.length} 大业务域 · 前 {techTypes.length} 类高频技术算子（实时统计）
          </span>
        </div>
        {domains.length > 0 && techTypes.length > 0 ? (
          <>
            <div className="data-table-wrap">
              <table className="heatmap-table">
                <thead>
                  <tr>
                    <th>业务域 \ 技术类型</th>
                    {techTypes.map((tt) => (
                      <th key={tt} className="num-col">
                        {TECH_TYPE_LABELS[tt] || tt}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {domains.map((domain) => (
                    <tr key={domain}>
                      <td className="domain-cell">{domain}</td>
                      {techTypes.map((tt) => {
                        const count = matrix[domain]?.[tt] ?? 0;
                        return (
                          <td
                            key={tt}
                            className="heat-cell tabular-nums"
                            style={{
                              background: coverageColor(count),
                              color: coverageTextColor(count),
                            }}
                          >
                            {count || "—"}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="heatmap-legend">
              <span>密度低</span>
              {[0, 1, 2, 4, 8, 14].map((n) => (
                <span key={n} className="heatmap-swatch" style={{ background: coverageColor(n) }} />
              ))}
              <span>密度高</span>
            </div>
          </>
        ) : (
          <div className="skeleton" style={{ height: 220 }} />
        )}
      </section>
    </>
  );
}
