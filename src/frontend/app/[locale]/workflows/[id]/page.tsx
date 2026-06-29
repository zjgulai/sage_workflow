"use client";
import { useState, useEffect } from "react";
import { useParams } from "next/navigation";
import Link from "next/link";
import { api } from "@/lib/api";
import { Workflow } from "@/lib/types";

export default function WorkflowDetail() {
  const params = useParams();
  const id = params.id as string;
  const [wf, setWf] = useState<Workflow | null>(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    api.getWorkflow(id).then(r => { setWf(r.data); setLoading(false); }).catch(() => setLoading(false));
  }, [id]);

  if (loading) return <div className="skeleton" style={{ height: 400 }} />;
  if (!wf) return <div className="empty-state"><h3>链路未找到</h3><Link href="/workflows" className="btn-primary" style={{marginTop:12,display:"inline-block"}}>返回连廊</Link></div>;

  return (
    <div>
      <div className="detail-header">
        <Link href="/workflows" className="back-link">← 返回业务连廊</Link>
        <h1 style={{ fontSize: 28, fontWeight: 900, letterSpacing: "-.02em", marginTop: 4 }}>{wf.name}</h1>
        <p className="lead">{wf.description}</p>
      </div>

      <div className="detail-grid">
        <div className="detail-section">
          <h3>涉及 Skill ({wf.skills.length})</h3>
          <ul style={{ listStyle: "none", padding: 0 }}>
            {wf.skills.map((s) => (
              <li key={s} style={{ padding: "4px 0" }}>
                <Link href={`/catalog/${s}`} style={{ color: "var(--accent)", fontWeight: 600 }}>{s}</Link>
              </li>
            ))}
          </ul>
        </div>
        <div className="detail-section">
          <h3>路由规则 ({wf.route_rule_ids.length})</h3>
          <ul style={{ listStyle: "none", padding: 0 }}>
            {wf.route_rule_ids.map((r) => <li key={r} style={{ padding: "4px 0", fontSize: 13, color: "var(--ink-2)" }}>{r}</li>)}
          </ul>
        </div>
        {wf.nodes && wf.nodes.length > 0 && (
          <div className="detail-section" style={{ gridColumn: "1/-1" }}>
            <h3>节点详情</h3>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              {wf.nodes.map((n) => (
                <div key={n.id} style={{ padding: "10px 14px", background: "var(--bg)", borderRadius: "var(--r-lg)", border: "1px solid var(--line)", fontSize: 13 }}>
                  <div style={{ fontWeight: 700 }}>{n.id}</div>
                  <div style={{ color: "var(--muted)", fontSize: 11 }}>{n.skill_name}</div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
