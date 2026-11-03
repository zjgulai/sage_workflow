"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { useLocale } from "next-intl";
import { ArrowLeft, ArrowRight, Link2, Network, Play, Route, Workflow as WorkflowIcon } from "lucide-react";
import { api } from "@/lib/api";
import { Workflow } from "@/lib/types";
import { COMPLEXITY_LABELS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";
import { workflowNodeSkillName } from "@/lib/skill-format";

export default function WorkflowDetail() {
  const params = useParams();
  const locale = useLocale();
  const id = params.id as string;
  const [wf, setWf] = useState<Workflow | null>(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    api
      .getWorkflow(id)
      .then((r) => {
        setWf(r.data);
        setLoading(false);
      })
      .catch(() => setLoading(false));
  }, [id]);

  if (loading) return <div className="skeleton" style={{ height: 380 }} />;
  if (!wf) {
    return (
      <div className="empty-state">
        <h2>链路未找到</h2>
        <div className="error-state-actions">
          <Link href={withLocale(locale, "/workflows")} className="btn-primary">
            返回业务连廊
          </Link>
        </div>
      </div>
    );
  }

  const pathItems = wf.nodes?.length
    ? wf.nodes.map((node, index) => {
        const skillName = workflowNodeSkillName(node);
        return {
          id: node.id || skillName || String(index + 1),
          skillName,
          role: node.role || node.description || "执行节点",
          domain: node.domain || wf.domain,
          complexity: node.complexity || "",
        };
      })
    : wf.skills.map((skillName, index) => ({
        id: String(index + 1),
        skillName,
        role: "执行节点",
        domain: wf.domain,
        complexity: "",
      }));

  return (
    <div>
      <div className="detail-header">
        <Link href={withLocale(locale, "/workflows")} className="back-link">
          <ArrowLeft size={14} />返回业务连廊
        </Link>
      </div>

      <section className="workflow-detail-hero">
        <div className="skill-detail-main">
          <div className="skill-spec-strip">
            <span className="skill-domain-indicator">
              <WorkflowIcon size={14} />
              {wf.domain}
            </span>
            <span className="spec-divider" />
            <span className="tabular-nums">{wf.skills.length} 个串联节点</span>
            <span className="spec-divider" />
            <span className="tabular-nums">{wf.route_rule_ids.length} 条路由规则</span>
          </div>
          <h1>{wf.name}</h1>
          <p>{wf.description}</p>
        </div>
        <aside className="workflow-start-card">
          <h2>
            <Play size={14} />入口编排节点
          </h2>
          <Link href={withLocale(locale, `/catalog/${wf.entry_skill}`)} className="mono-id">
            {wf.entry_skill}
          </Link>
          <p>从入口 Skill 启动，按路由阈值依次推进至下游节点。</p>
          <Link href={withLocale(locale, "/run")} className="btn-primary">
            在工作台中运行此链路
          </Link>
        </aside>
      </section>

      <div className="workflow-detail-layout">
        <section className="detail-section">
          <div className="section-title-row">
            <h2>
              <Network size={15} />执行拓扑序列
            </h2>
            <span className="tabular-nums">共 {pathItems.length} 步</span>
          </div>
          <div className="workflow-timeline">
            {pathItems.map((node, index) => (
              <Link
                key={`${node.id}-${node.skillName || index}`}
                href={withLocale(locale, `/catalog/${node.skillName}`)}
                className="workflow-timeline-row"
              >
                <span className="timeline-step-badge tabular-nums">
                  {String(index + 1).padStart(2, "0")}
                </span>
                <div className="timeline-step-main">
                  <strong className="mono-id">{node.skillName}</strong>
                  <span>
                    {node.role}
                    {node.domain ? ` · ${node.domain}` : ""}
                  </span>
                </div>
                <div className="timeline-step-meta">
                  {node.complexity && (
                    <span className="tag">{COMPLEXITY_LABELS[node.complexity] || node.complexity}</span>
                  )}
                  <ArrowRight size={14} />
                </div>
              </Link>
            ))}
          </div>
        </section>

        <aside className="detail-section">
          <div className="section-title-row">
            <h2>
              <Route size={15} />关联路由规则
            </h2>
            <span className="tabular-nums">{wf.route_rule_ids.length} 条</span>
          </div>
          <div className="route-rule-list">
            {wf.route_rule_ids.length > 0 ? (
              wf.route_rule_ids.map((rule) => (
                <span key={rule} className="mono-id">
                  <Link2 size={13} />
                  {rule}
                </span>
              ))
            ) : (
              <p>暂无显式路由规则。</p>
            )}
          </div>
        </aside>
      </div>
    </div>
  );
}
