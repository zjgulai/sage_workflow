"use client";
import { useMemo, useState } from "react";
import {
  Building2,
  ChevronRight,
  ChevronsDownUp,
  ChevronsUpDown,
  Search,
  X,
} from "lucide-react";
import { ScenarioData, ScenarioS2, TaxonomyData } from "@/lib/types";
import XpertSkillDrawer from "./xpert-skill-drawer";

interface S2Row {
  ind: string;
  s2: string;
  node: ScenarioS2;
}

export default function TaskScenarioBrowser({
  scenarios,
  taxonomy,
}: {
  scenarios: ScenarioData;
  taxonomy: TaxonomyData;
}) {
  const [query, setQuery] = useState("");
  const [openS2, setOpenS2] = useState<Set<string>>(new Set());
  const [xpertTid, setXpertTid] = useState<string | null>(null);

  const expertById = useMemo(
    () => new Map(taxonomy.experts.map((e) => [e.id, e])),
    [taxonomy.experts]
  );

  // s2 workflow -> expert id -> tid count
  const s2Experts = useMemo(() => {
    const m = new Map<string, Map<string, number>>();
    for (const t of taxonomy.tids) {
      for (const eid of t.experts) {
        if (!m.has(t.s2)) m.set(t.s2, new Map());
        const mm = m.get(t.s2)!;
        mm.set(eid, (mm.get(eid) ?? 0) + 1);
      }
    }
    return m;
  }, [taxonomy.tids]);

  const rows = useMemo<S2Row[]>(() => {
    const out: S2Row[] = [];
    for (const [ind, indNode] of Object.entries(scenarios.tree)) {
      for (const [s2, node] of Object.entries(indNode.s2)) {
        out.push({ ind, s2, node });
      }
    }
    return out;
  }, [scenarios]);

  const q = query.trim();
  const s2Matches = (r: S2Row) =>
    !q ||
    r.s2.includes(q) ||
    Object.keys(r.node.s3).some((name) => name.includes(q));
  const visible = rows.filter(s2Matches);

  const s3Entries = (r: S2Row) =>
    Object.entries(r.node.s3).filter(
      ([name]) => !q || name.includes(q) || r.s2.includes(q)
    );

  const isOpen = (key: string) => (q ? true : openS2.has(key));
  const toggle = (key: string) => {
    const next = new Set(openS2);
    if (next.has(key)) next.delete(key);
    else next.add(key);
    setOpenS2(next);
  };
  const expandAll = () => setOpenS2(new Set(rows.map((r) => `${r.ind}${r.s2}`)));
  const collapseAll = () => setOpenS2(new Set());

  const expertTags = (s2: string) => {
    const m = s2Experts.get(s2);
    if (!m) return null;
    const top = [...m.entries()].sort((a, b) => b[1] - a[1]).slice(0, 3);
    const rest = m.size - top.length;
    return { top, rest };
  };

  const totalS3 = rows.reduce(
    (n, r) => n + Object.keys(r.node.s3).length,
    0
  );

  return (
    <div className="tk-wrap">
      <div className="oe-toolbar">
        <div className="cat-search">
          <Search size={14} />
          <input
            value={query}
            onChange={(ev) => setQuery(ev.target.value)}
            placeholder="搜索工作流 / 三级场景…"
            aria-label="搜索任务场景"
          />
          {query && (
            <button
              type="button"
              className="cat-search-clear"
              onClick={() => setQuery("")}
              aria-label="清除搜索"
            >
              <X size={13} />
            </button>
          )}
        </div>
        <div className="oe-tools">
          <span className="oe-summary tabular-nums">
            {q
              ? `${visible.length} 个工作流匹配`
              : `${rows.length} 个工作流 · ${totalS3} 个三级场景 · ${scenarios.total} 个任务`}
          </span>
          <button type="button" className="oe-mini" onClick={expandAll}>
            <ChevronsUpDown size={13} />
            展开
          </button>
          <button type="button" className="oe-mini" onClick={collapseAll}>
            <ChevronsDownUp size={13} />
            收起
          </button>
        </div>
      </div>

      <div className="tk-panel">
        {Object.entries(scenarios.tree).map(([industry, indNode]) => {
          const indRows = visible.filter((r) => r.ind === industry);
          if (indRows.length === 0) return null;
          return (
            <div key={industry} className="tk-ind">
              <div className="tk-ind-head">
                <Building2 size={15} className="tk-ind-icon" />
                <span className="tk-ind-name">{industry}</span>
                <span className="tk-ind-meta tabular-nums">
                  {indRows.length} 个工作流 · {indNode.count} 个任务
                </span>
              </div>
              <div className="tk-s2-grid">
                {indRows.map((r) => {
                  const key = `${r.ind}${r.s2}`;
                  const open = isOpen(key);
                  const experts = expertTags(r.s2);
                  const s3s = s3Entries(r);
                  return (
                    <div key={key} className={`tk-s2${open ? " open" : ""}`}>
                      <button
                        type="button"
                        className="tk-s2-head"
                        onClick={() => toggle(key)}
                      >
                        <ChevronRight size={13} className="otree-chev" />
                        <span className="tk-s2-name" title={r.s2}>
                          {r.s2}
                        </span>
                        {experts && (
                          <span
                            className="tk-s2-exp"
                            title={experts.top
                              .map(([eid]) => eid)
                              .join("、")}
                          >
                            {experts.top
                              .map(([eid]) => {
                                const e = expertById.get(eid);
                                return e ? e.alias : eid;
                              })
                              .join("·")}
                            {experts.rest > 0 ? `+${experts.rest}` : ""}
                          </span>
                        )}
                        <span className="tk-s2-count tabular-nums">
                          {r.node.count}
                        </span>
                      </button>
                      {open && (
                        <div className="tk-s2-body">
                          {s3s.length === 0 && (
                            <div className="tk-empty">无匹配场景</div>
                          )}
                          {s3s.map(([s3Name, s3Node]) => (
                            <div key={s3Name} className="tk-s3">
                              <span className="tk-s3-name" title={s3Name}>
                                {s3Name}
                              </span>
                              <span className="tk-tids">
                                {s3Node.tids.map((tid) => (
                                  <button
                                    key={tid}
                                    type="button"
                                    className="sc-tid"
                                    title={`tid ${tid}`}
                                    onClick={() => setXpertTid(tid)}
                                  >
                                    {tid.slice(-6)}
                                  </button>
                                ))}
                              </span>
                              <span className="tk-s3-count tabular-nums">
                                {s3Node.count}
                              </span>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })}
        {visible.length === 0 && (
          <div className="empty-state">
            <h2>没有匹配的任务场景</h2>
            <p>请尝试其他关键词。</p>
          </div>
        )}
      </div>

      {xpertTid && (
        <XpertSkillDrawer tid={xpertTid} onClose={() => setXpertTid(null)} />
      )}
    </div>
  );
}
