"use client";
import { useEffect, useMemo, useState } from "react";
import { ChevronDown, ChevronRight, Package, Users, Wrench } from "lucide-react";
import { api } from "@/lib/api";
import { PresetsData, TaxonomyData, WorkflowPreset } from "@/lib/types";

export default function ScenarioPlans({
  presets,
  taxonomy,
}: {
  presets: PresetsData;
  taxonomy: TaxonomyData;
}) {
  const [openPb, setOpenPb] = useState<string | null>(null);

  const expertById = useMemo(
    () => new Map(taxonomy.experts.map((e) => [e.id, e])),
    [taxonomy.experts]
  );
  const pbById = useMemo(
    () => new Map(presets.playbooks.map((p) => [p.id.replace("wf-", ""), p])),
    [presets.playbooks]
  );

  // family -> tid benchmark count via expert overlap
  const familyTids = useMemo(() => {
    const m = new Map<string, { count: number; s2: Map<string, number> }>();
    for (const w of presets.workflows) {
      const eset = new Set(w.member_experts);
      let count = 0;
      const s2 = new Map<string, number>();
      for (const t of taxonomy.tids) {
        if (t.experts.some((eid) => eset.has(eid))) {
          count++;
          s2.set(t.s2, (s2.get(t.s2) ?? 0) + 1);
        }
      }
      m.set(w.id, { count, s2 });
    }
    return m;
  }, [presets.workflows, taxonomy.tids]);

  const renderWorkflow = (w: WorkflowPreset) => {
    const pb = pbById.get(w.categories[0] ?? "");
    const tidInfo = familyTids.get(w.id);
    const topS2 = tidInfo
      ? [...tidInfo.s2.entries()].sort((a, b) => b[1] - a[1]).slice(0, 3)
      : [];
    const open = openPb === w.id;
    return (
      <div key={w.id} className="sp-card">
        <div className="sp-head">
          <div>
            <h3 className="sp-title">{w.name}</h3>
            <p className="sp-desc">{w.description}</p>
          </div>
          <div className="sp-badges">
            <span className="sp-badge" title="已安装技能">
              <Wrench size={12} /> {w.member_skills.length}
            </span>
            <span className="sp-badge" title="覆盖专家">
              <Users size={12} /> {w.member_experts.length}
            </span>
            <span className="sp-badge" title="待物化供给">
              <Package size={12} /> {w.pending_supply_count}
            </span>
            {tidInfo && tidInfo.count > 0 && (
              <span className="sp-badge sp-badge-tid" title="tid 标杆案例数">
                tid {tidInfo.count}
              </span>
            )}
          </div>
        </div>

        <p className="sp-persona">{w.persona}</p>

        {w.member_skills.length > 0 && (
          <div className="sp-row">
            <span className="sp-label">已安装技能</span>
            <div className="sp-chips">
              {w.member_skills.map((n) => {
                const preset = presets.presets.find((p) =>
                  p.skills.some((s) => s.name === n)
                );
                const ver = preset?.skills.find((s) => s.name === n)?.version;
                return (
                  <code key={n} className="sp-chip" title={n}>
                    {n}
                    {ver ? `@${ver}` : ""}
                  </code>
                );
              })}
            </div>
          </div>
        )}

        {w.member_experts.length > 0 && (
          <div className="sp-row">
            <span className="sp-label">归位专家</span>
            <div className="sp-chips">
              {w.member_experts.map((eid) => {
                const e = expertById.get(eid);
                return (
                  <span key={eid} className="sp-chip sp-chip-exp" title={eid}>
                    {e?.display_alias || e?.alias || eid}
                  </span>
                );
              })}
            </div>
          </div>
        )}

        {topS2.length > 0 && (
          <div className="sp-row">
            <span className="sp-label">标杆工作流</span>
            <span className="sp-s2">
              {topS2.map(([s2, n]) => `${s2}（${n}）`).join("、")}
            </span>
          </div>
        )}

        {pb && (
          <button
            type="button"
            className="sp-pb-toggle"
            onClick={() => setOpenPb(open ? null : w.id)}
          >
            {open ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
            Playbook v1
          </button>
        )}
        {open && pb && (
          <pre className="sp-pb-content">{pb.content}</pre>
        )}
      </div>
    );
  };

  return (
    <div className="sp-wrap">
      <div className="oe-summary">
        {presets.workflows.length} 个场景家族 ·{" "}
        {presets.presets.length} 个专家预设 ·{" "}
        {presets.presets.reduce((n, p) => n + p.skills.length, 0)} 个已安装技能 pin ·{" "}
        {presets.presets.reduce((n, p) => n + p.pending_supply.length, 0)} 项待物化供给
      </div>
      <div className="sp-grid">{presets.workflows.map(renderWorkflow)}</div>
    </div>
  );
}
