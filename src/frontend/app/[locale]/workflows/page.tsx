"use client";
import { useState, useEffect } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import type { LucideIcon } from "lucide-react";
import { AlertTriangle, ArrowRight, Link2, Package, Rocket, Search, Zap } from "lucide-react";
import { api } from "@/lib/api";
import { Workflow } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

const WF_ICONS: Record<string, LucideIcon> = { Search, Rocket, Zap, Package };

export default function Workflows() {
  const locale = useLocale();
  const [workflows, setWorkflows] = useState<Workflow[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    api
      .getWorkflows()
      .then((r) => {
        setWorkflows(r.data);
        setLoading(false);
      })
      .catch(() => {
        setError(true);
        setLoading(false);
      });
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>业务连廊</h1>
        <p className="lead">
          从业务目标到执行动作的标准决策链路。选择一条链路，审阅其节点执行顺序与路由触发规则。
        </p>
      </div>
      {loading ? (
        <div className="workflow-grid">
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="skeleton" style={{ height: 180 }} />
          ))}
        </div>
      ) : error || workflows.length === 0 ? (
        <div className="empty-state">
          <h2>
            {error ? (
              <span className="empty-title-inline">
                <AlertTriangle size={18} />无法连接后端服务
              </span>
            ) : (
              "暂无工作流数据"
            )}
          </h2>
          <p>请确认后端服务已启动 (http://localhost:8000)</p>
        </div>
      ) : (
        <div className="workflow-grid">
          {workflows.map((wf) => {
            const Icon = WF_ICONS[wf.icon] || Link2;
            return (
              <Link key={wf.id} href={withLocale(locale, `/workflows/${wf.id}`)} className="workflow-card">
                <div className="workflow-card-top">
                  <span className="wc-icon">
                    <Icon size={18} strokeWidth={2} />
                  </span>
                  <div className="wc-stats tabular-nums">
                    <span className="tag">{wf.domain}</span>
                    <span>{wf.skills.length} 节点</span>
                    <span>{wf.route_rule_ids.length} 路由</span>
                  </div>
                </div>
                <h2>{wf.name}</h2>
                <p className="wc-desc">{wf.description}</p>
                <div className="wc-path">
                  {wf.skills.slice(0, 4).map((s, i) => (
                    <span key={s} className="wc-step-chip">
                      <small className="tabular-nums">{String(i + 1).padStart(2, "0")}</small>
                      <span className="mono-id">{s}</span>
                    </span>
                  ))}
                  {wf.skills.length > 4 && (
                    <span className="wc-more tabular-nums">+{wf.skills.length - 4}</span>
                  )}
                </div>
                <div className="workflow-card-foot">
                  <span className="mono-id">entry: {wf.entry_skill}</span>
                  <span className="link-arrow-sm">
                    查看拓扑 <ArrowRight size={13} />
                  </span>
                </div>
              </Link>
            );
          })}
        </div>
      )}
    </>
  );
}
