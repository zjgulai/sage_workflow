"use client";
import { useState, useEffect } from "react";
import Link from "next/link";
import { api } from "@/lib/api";
import { Workflow } from "@/lib/types";

const WF_ICONS: Record<string, string> = { Search: "🔍", Rocket: "🚀", Zap: "⚡", Package: "📦" };

export default function Workflows() {
  const [workflows, setWorkflows] = useState<Workflow[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(false);

  useEffect(() => {
    api.getWorkflows()
      .then(r => { setWorkflows(r.data); setLoading(false); })
      .catch(() => { setError(true); setLoading(false); });
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>业务连廊</h1>
        <p className="lead">从业务目标到执行动作的完整决策链路。选择一条链路，系统展示每个节点的依赖关系和必需输入。</p>
      </div>
      {loading ? (
        <div className="workflow-grid">
          {[1,2,3,4].map(i => <div key={i} className="skeleton" style={{ height: 160 }} />)}
        </div>
      ) : error || workflows.length === 0 ? (
        <div className="empty-state">
          <h3>{error ? "⚠️ 无法连接后端服务" : "暂无工作流数据"}</h3>
          <p>请确认后端服务已启动 (http://localhost:8000)</p>
        </div>
      ) : (
        <div className="workflow-grid">
          {workflows.map((wf) => (
            <Link key={wf.id} href={`/workflows/${wf.id}`} className="workflow-card">
              <div className="wc-icon" style={{ background: wf.color + "15", color: wf.color }}>
                {WF_ICONS[wf.icon] || "🔗"}
              </div>
              <h3>{wf.name}</h3>
              <p className="wc-desc">{wf.description}</p>
              <div className="wc-stats">
                <span>{wf.skills.length} 个 Skill</span>
                <span>{wf.route_rule_ids.length} 条路由</span>
              </div>
              <div className="wc-path">
                {wf.skills.slice(0, 5).map((s, i) => (
                  <span key={s}>{i > 0 && <span className="wc-arrow">→</span>}{s}</span>
                ))}
                {wf.skills.length > 5 && <span>+{wf.skills.length - 5}</span>}
              </div>
            </Link>
          ))}
        </div>
      )}
    </>
  );
}
