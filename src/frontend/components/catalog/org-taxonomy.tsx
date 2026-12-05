"use client";
import { useMemo, useState } from "react";
import { TaxonomyData, TaxonomyExpert } from "@/lib/types";

function orgNameOf(taxonomy: TaxonomyData, planeId: string | null): string {
  if (!planeId) return "";
  return taxonomy.orgs.find((o) => o.id === planeId)?.name || planeId;
}

function scenarioTitleOf(taxonomy: TaxonomyData, key: string | null): string {
  if (!key) return "";
  for (const s of taxonomy.scenarios) {
    if (s.key === key) return s.title;
    const sub = s.subs.find((x) => x.key === key);
    if (sub) return `${s.title} · ${sub.title}`;
  }
  return key;
}

export default function OrgTaxonomy({ taxonomy }: { taxonomy: TaxonomyData }) {
  const [orgFilter, setOrgFilter] = useState("");
  const [scenFilter, setScenFilter] = useState("");

  const counts = taxonomy.meta?.counts || {};

  const scenOptions = useMemo(() => {
    const opts: { key: string; label: string }[] = [];
    for (const s of taxonomy.scenarios) {
      opts.push({ key: s.key, label: s.title });
      for (const sub of s.subs) opts.push({ key: sub.key, label: `　${sub.title}` });
    }
    return opts;
  }, [taxonomy.scenarios]);

  const experts = useMemo(() => {
    return taxonomy.experts.filter((e: TaxonomyExpert) => {
      if (orgFilter) {
        const isMgt = e.kind === "MGT";
        if (orgFilter === "MGT-LAYER" ? !isMgt : isMgt || e.plane !== orgFilter) return false;
      }
      if (scenFilter) {
        const hit = e.assigned_skills.some(
          (s) => s.scenario === scenFilter || s.sub === scenFilter
        );
        if (!hit) return false;
      }
      return true;
    });
  }, [taxonomy.experts, orgFilter, scenFilter]);

  // expert -> s2 workflow -> tid count (from Phase-2 mappings)
  const expertTasks = useMemo(() => {
    const m = new Map<string, Map<string, number>>();
    for (const t of taxonomy.tids) {
      for (const eid of t.experts) {
        if (!m.has(eid)) m.set(eid, new Map());
        const mm = m.get(eid)!;
        mm.set(t.s2, (mm.get(t.s2) ?? 0) + 1);
      }
    }
    return m;
  }, [taxonomy.tids]);

  // expert -> lute skill names (Sanbao bridge + Phase-2 mappings)
  const expertLuteSkills = useMemo(() => {
    const m = new Map<string, string[]>();
    for (const s of taxonomy.lute_skills) {
      for (const eid of s.experts) {
        if (!m.has(eid)) m.set(eid, []);
        m.get(eid)!.push(s.name);
      }
    }
    return m;
  }, [taxonomy.lute_skills]);

  return (
    <section className="sc-panel">
      <div className="sc-head">
        <h2>组织 × 场景 × 专家</h2>
        <span className="sc-summary">
          {counts.orgs ?? 0} 个组织单元 · {counts.scenarios ?? 0} 大场景 / {counts.subs ?? 0} 细分 ·{" "}
          {counts.experts ?? 0} 个数字员工 · 技能归位 {counts.lute_skills ?? 0} · 任务 {counts.tids ?? 0}
        </span>
      </div>

      <div className="ot-filters">
        <div className="filter-pill-row">
          <button
            type="button"
            className={`filter-pill ${orgFilter === "" ? "active" : ""}`}
            onClick={() => setOrgFilter("")}
          >
            全部组织
          </button>
          {taxonomy.orgs.map((o) => (
            <button
              key={o.id}
              type="button"
              className={`filter-pill ${orgFilter === o.id ? "active" : ""}`}
              onClick={() => setOrgFilter(o.id)}
            >
              {o.name} · {o.role_ids.length}
            </button>
          ))}
        </div>
        <div className="filter-pill-row">
          <button
            type="button"
            className={`filter-pill ${scenFilter === "" ? "active" : ""}`}
            onClick={() => setScenFilter("")}
          >
            全部场景
          </button>
          {scenOptions.map((o) => (
            <button
              key={o.key}
              type="button"
              className={`filter-pill ${scenFilter === o.key ? "active" : ""}`}
              onClick={() => setScenFilter(o.key)}
              title={o.label.trim()}
            >
              {o.label.trim()}
            </button>
          ))}
        </div>
      </div>

      <div className="ot-expert-grid">
        {experts.map((e) => (
          <details key={e.id} className="ot-expert">
            <summary>
              <span className="ot-alias">{e.display_alias || e.alias}</span>
              <span className="ot-title">{e.title}</span>
              <span className="ot-tags">
                {e.group && <span className="tag">{e.group}</span>}
                {e.plane && <span className="tag tag-dim">{orgNameOf(taxonomy, e.plane)}</span>}
              </span>
              <span className="sc-count tabular-nums">
                {e.assigned_skills.length} 技能 · {e.supply.length} 供给
              </span>
            </summary>
            <div className="ot-body">
              <p className="ot-mission">{e.display_mission}</p>
              {e.principle && <p className="ot-principle">原则：{e.principle}</p>}
              {e.skills.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">岗位能力（{e.skills.length}）</div>
                  <div className="ot-chips">
                    {e.skills.map((s) => (
                      <span key={s} className="ot-chip">{s}</span>
                    ))}
                  </div>
                </div>
              )}
              {e.supply.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">技能供给（{e.supply.length}）</div>
                  <div className="ot-supply">
                    {e.supply.map((s) => (
                      <code key={s} className="ot-supply-id">{s}</code>
                    ))}
                  </div>
                </div>
              )}
              {e.assigned_skills.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">已归位技能（{e.assigned_skills.length}）</div>
                  <ul className="ot-assigned">
                    {e.assigned_skills.map((s) => (
                      <li key={s.name}>
                        <code>{s.name}</code>
                        {(s.scenario || s.sub) && (
                          <span className="ot-scene">
                            {scenarioTitleOf(taxonomy, s.sub || s.scenario)}
                          </span>
                        )}
                      </li>
                    ))}
                  </ul>
                </div>
              )}
              {(expertTasks.get(e.id)?.size ?? 0) > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    任务场景（{[...(expertTasks.get(e.id)?.values() ?? [])].reduce((a, b) => a + b, 0)} 任务）
                  </div>
                  <ul className="ot-assigned">
                    {[...(expertTasks.get(e.id) ?? new Map()).entries()]
                      .sort((a, b) => b[1] - a[1])
                      .map(([s2, n]) => (
                        <li key={s2}>
                          <span>{s2}</span>
                          <span className="sc-count tabular-nums">{n}</span>
                        </li>
                      ))}
                  </ul>
                </div>
              )}
              {(expertLuteSkills.get(e.id)?.length ?? 0) > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">仓内技能（{expertLuteSkills.get(e.id)!.length}）</div>
                  <div className="ot-chips">
                    {expertLuteSkills.get(e.id)!.map((n) => (
                      <code key={n} className="ot-supply-id">{n}</code>
                    ))}
                  </div>
                </div>
              )}
            </div>
          </details>
        ))}
        {experts.length === 0 && (
          <div className="empty-state"><p>当前筛选条件下没有专家。</p></div>
        )}
      </div>
    </section>
  );
}
