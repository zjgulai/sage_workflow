"use client";
import { useMemo, useState } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import {
  Bot,
  Building2,
  ChevronRight,
  ChevronsDownUp,
  ChevronsUpDown,
  CircleDashed,
  Search,
  X,
} from "lucide-react";
import {
  TaxonomyAssignedSkill,
  TaxonomyData,
  TaxonomyExpert,
  TaxonomyLuteSkill,
  TaxonomyTid,
} from "@/lib/types";
import { withLocale } from "@/lib/locale-path";
import XpertSkillDrawer from "./xpert-skill-drawer";

function resolveL1(taxonomy: TaxonomyData, key: string | null | undefined): string | null {
  if (!key) return null;
  for (const s of taxonomy.scenarios) {
    if (s.key === key) return s.key;
    if (s.subs.some((x) => x.key === key)) return s.key;
  }
  return null;
}

function sceneLabel(taxonomy: TaxonomyData, sk: TaxonomyAssignedSkill): string | null {
  const val = sk.sub || sk.scenario;
  if (!val) return null;
  for (const s of taxonomy.scenarios) {
    if (s.key === val) return `${s.letter} ${s.title}`;
    const sub = s.subs.find((x) => x.key === val);
    if (sub) return `${s.letter} ${s.title} · ${sub.title}`;
  }
  return val;
}

export default function OrgExplorer({ taxonomy }: { taxonomy: TaxonomyData }) {
  const locale = useLocale();
  const localized = (href: string) => withLocale(locale, href);

  const [query, setQuery] = useState("");
  const [openOrgs, setOpenOrgs] = useState<Set<string>>(
    () => new Set(taxonomy.orgs.map((o) => o.id))
  );
  const [openScens, setOpenScens] = useState<Set<string>>(new Set());
  const [openS2, setOpenS2] = useState<Set<string> | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [xpertTid, setXpertTid] = useState<string | null>(null);

  const expertById = useMemo(
    () => new Map(taxonomy.experts.map((e) => [e.id, e])),
    [taxonomy.experts]
  );

  const tidsByExpert = useMemo(() => {
    const m = new Map<string, TaxonomyTid[]>();
    for (const t of taxonomy.tids) {
      for (const eid of t.experts) {
        const arr = m.get(eid);
        if (arr) arr.push(t);
        else m.set(eid, [t]);
      }
    }
    return m;
  }, [taxonomy.tids]);

  const luteByExpert = useMemo(() => {
    const m = new Map<string, TaxonomyLuteSkill[]>();
    for (const s of taxonomy.lute_skills) {
      for (const eid of s.experts) {
        const arr = m.get(eid);
        if (arr) arr.push(s);
        else m.set(eid, [s]);
      }
    }
    return m;
  }, [taxonomy.lute_skills]);

  const scenIndex = useMemo(
    () => new Map(taxonomy.scenarios.map((s, i) => [s.key, i])),
    [taxonomy.scenarios]
  );

  // expert -> { primary L1 scenario, coverage list, tid total }
  const expertInfo = useMemo(() => {
    const m = new Map<string, { primary: string | null; coverage: string[]; tidTotal: number }>();
    for (const e of taxonomy.experts) {
      const counts = new Map<string, number>();
      for (const sk of e.assigned_skills) {
        for (const v of [sk.scenario, sk.sub]) {
          const l1 = resolveL1(taxonomy, v);
          if (l1) counts.set(l1, (counts.get(l1) ?? 0) + 1);
        }
      }
      const sorted = [...counts.entries()].sort(
        (a, b) =>
          b[1] - a[1] ||
          (scenIndex.get(a[0]) ?? 99) - (scenIndex.get(b[0]) ?? 99)
      );
      m.set(e.id, {
        primary: sorted[0]?.[0] ?? null,
        coverage: sorted.map(([k]) => k),
        tidTotal: tidsByExpert.get(e.id)?.length ?? 0,
      });
    }
    return m;
  }, [taxonomy, tidsByExpert, scenIndex]);

  // org -> experts grouped by primary scenario (null group = 未归位)
  const orgTrees = useMemo(
    () =>
      taxonomy.orgs.map((org) => {
        const experts = taxonomy.experts.filter((e) =>
          org.kind === "mgt_layer" ? e.kind === "MGT" : e.plane === org.id
        );
        const groups = new Map<string | null, TaxonomyExpert[]>();
        for (const e of experts) {
          const p = expertInfo.get(e.id)?.primary ?? null;
          const arr = groups.get(p);
          if (arr) arr.push(e);
          else groups.set(p, [e]);
        }
        const ordered = [...groups.entries()].sort((a, b) => {
          if (a[0] === null) return 1;
          if (b[0] === null) return -1;
          return (scenIndex.get(a[0]) ?? 99) - (scenIndex.get(b[0]) ?? 99);
        });
        const tidTotal = experts.reduce(
          (n, e) => n + (expertInfo.get(e.id)?.tidTotal ?? 0),
          0
        );
        const luteTotal = experts.reduce(
          (n, e) => n + (luteByExpert.get(e.id)?.length ?? 0),
          0
        );
        return { org, experts, groups: ordered, tidTotal, luteTotal };
      }),
    [taxonomy, expertInfo, luteByExpert, scenIndex]
  );

  const q = query.trim().toLowerCase();
  const matchExpert = (e: TaxonomyExpert) =>
    !q ||
    [e.id, e.alias, e.display_alias, e.title, e.display_mission, e.group ?? ""]
      .filter(Boolean)
      .some((v) => String(v).toLowerCase().includes(q));

  const visibleOrgs = useMemo(
    () =>
      orgTrees
        .map((t) => ({ ...t, matchExperts: t.experts.filter(matchExpert) }))
        .filter((t) => !q || t.matchExperts.length > 0),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [orgTrees, q]
  );

  const scenKey = (orgId: string, scen: string) => `${orgId}:${scen}`;
  const isOrgOpen = (orgId: string) => q ? true : openOrgs.has(orgId);
  const isScenOpen = (orgId: string, scen: string) =>
    q ? true : openScens.has(scenKey(orgId, scen));

  const toggleIn = (set: Set<string>, key: string, apply: (s: Set<string>) => void) => {
    const next = new Set(set);
    if (next.has(key)) next.delete(key);
    else next.add(key);
    apply(next);
  };

  const expandAll = () => {
    setOpenOrgs(new Set(taxonomy.orgs.map((o) => o.id)));
    const sc = new Set<string>();
    for (const t of orgTrees)
      for (const [k] of t.groups) if (k) sc.add(scenKey(t.org.id, k));
    setOpenScens(sc);
  };
  const collapseAll = () => {
    setOpenOrgs(new Set());
    setOpenScens(new Set());
  };

  const firstExpertId = useMemo(() => {
    for (const t of orgTrees) if (t.experts.length) return t.experts[0].id;
    return null;
  }, [orgTrees]);

  const activeId =
    selectedId && expertById.has(selectedId) ? selectedId : firstExpertId;
  const activeExpert = activeId ? expertById.get(activeId) : undefined;
  const activeOrg = activeExpert
    ? taxonomy.orgs.find(
        (o) =>
          (o.kind === "mgt_layer" ? activeExpert.kind === "MGT" : o.id === activeExpert.plane)
      )
    : undefined;

  // selected expert -> task scenarios grouped s2 -> s3 -> tids
  const tidGroups = useMemo(() => {
    const tids = activeId ? tidsByExpert.get(activeId) ?? [] : [];
    const m = new Map<string, Map<string, string[]>>();
    for (const t of tids) {
      if (!m.has(t.s2)) m.set(t.s2, new Map());
      const s3m = m.get(t.s2)!;
      const arr = s3m.get(t.s3);
      if (arr) arr.push(t.tid);
      else s3m.set(t.s3, [t.tid]);
    }
    return [...m.entries()]
      .map(([s2, s3m]) => ({
        s2,
        total: [...s3m.values()].reduce((a, b) => a + b.length, 0),
        s3: [...s3m.entries()].sort((a, b) => b[1].length - a[1].length),
      }))
      .sort((a, b) => b.total - a.total);
  }, [activeId, tidsByExpert]);

  const s2Keys = tidGroups.map((g) => g.s2);
  const isS2Open = (s2: string) =>
    openS2 ? openS2.has(s2) : s2 === s2Keys[0];
  const toggleS2 = (s2: string) => {
    const cur = new Set(s2Keys.filter(isS2Open));
    if (cur.has(s2)) cur.delete(s2);
    else cur.add(s2);
    setOpenS2(cur);
  };

  const activeLute = activeId ? luteByExpert.get(activeId) ?? [] : [];
  const activeTids = activeId ? tidsByExpert.get(activeId) ?? [] : [];

  const expertRow = (e: TaxonomyExpert) => {
    const info = expertInfo.get(e.id);
    const sel = e.id === activeId;
    const label = e.display_alias || e.alias;
    return (
      <li key={e.id}>
        <button
          type="button"
          className={`otree-row otree-exp${sel ? " sel" : ""}`}
          onClick={() => {
            setSelectedId(e.id);
            setOpenS2(null);
          }}
          title={`${e.title}${info && info.coverage.length > 1 ? ` · 覆盖 ${info.coverage.length} 个业务场景` : ""}`}
        >
          <Bot size={13} className="otree-exp-icon" />
          <span className="otree-alias">{label}</span>
          <span className="otree-title">{e.title}</span>
          <span className="otree-side">
            {info && info.coverage.length > 1 && (
              <span className="otree-more">{info.coverage.length} 场景</span>
            )}
            {info && info.tidTotal > 0 && (
              <span className="otree-count hot tabular-nums">{info.tidTotal}</span>
            )}
          </span>
        </button>
      </li>
    );
  };

  const totalExperts = taxonomy.experts.length;
  const totalTids = taxonomy.tids.length;

  return (
    <div className="oe-wrap">
      <div className="oe-toolbar">
        <div className="cat-search">
          <Search size={14} />
          <input
            value={query}
            onChange={(ev) => setQuery(ev.target.value)}
            placeholder="搜索专家：别名 / 职位 / 职责 / 场景…"
            aria-label="搜索专家"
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
              ? `${visibleOrgs.reduce((n, t) => n + t.matchExperts.length, 0)} 位匹配专家`
              : `${totalExperts} 位专家 · ${totalTids} 个任务 · ${taxonomy.lute_skills.length} 个仓内技能`}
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

      <div className="org-layout">
        <div className="org-tree-panel">
          <div className="org-tree-scroll">
            <ul className="otree">
              {visibleOrgs.map(({ org, experts, groups, tidTotal, matchExperts }) => {
                const orgOpen = isOrgOpen(org.id);
                return (
                  <li key={org.id} className="otree-org">
                    <button
                      type="button"
                      className={`otree-row otree-org-row${orgOpen ? " open" : ""}`}
                      onClick={() =>
                        toggleIn(openOrgs, org.id, setOpenOrgs)
                      }
                    >
                      <ChevronRight size={13} className="otree-chev" />
                      <Building2 size={14} className="otree-org-icon" />
                      <span className="otree-org-name">{org.name}</span>
                      <span className="otree-side">
                        <span className="otree-count tabular-nums">
                          {q ? matchExperts.length : experts.length}
                        </span>
                        <span className="otree-tids tabular-nums">
                          {q
                            ? matchExperts.reduce(
                                (n, e) =>
                                  n + (expertInfo.get(e.id)?.tidTotal ?? 0),
                                0
                              )
                            : tidTotal}{" "}
                          任务
                        </span>
                      </span>
                    </button>
                    {orgOpen && (
                      <ul className="otree-branch">
                        {q
                          ? matchExperts.map(expertRow)
                          : groups.map(([scen, members]) => {
                              const sk = scen ? scenKey(org.id, scen) : null;
                              const open = scen ? isScenOpen(org.id, scen) : true;
                              const scenTitle = scen
                                ? (() => {
                                    const s = taxonomy.scenarios.find(
                                      (x) => x.key === scen
                                    );
                                    return s ? `${s.letter} ${s.title}` : scen;
                                  })()
                                : "未归位场景";
                              return (
                                <li key={scen ?? "none"} className="otree-scen">
                                  {scen ? (
                                    <button
                                      type="button"
                                      className={`otree-row otree-scen-row${open ? " open" : ""}`}
                                      onClick={() =>
                                        toggleIn(
                                          openScens,
                                          sk!,
                                          setOpenScens
                                        )
                                      }
                                    >
                                      <ChevronRight size={13} className="otree-chev" />
                                      <span className="otree-letter">
                                        {taxonomy.scenarios.find(
                                          (x) => x.key === scen
                                        )?.letter ?? "·"}
                                      </span>
                                      <span className="otree-scen-name">
                                        {scenTitle}
                                      </span>
                                      <span className="otree-count tabular-nums">
                                        {members.length}
                                      </span>
                                    </button>
                                  ) : (
                                    <div className="otree-row otree-scen-row static">
                                      <span className="otree-letter dim">
                                        <CircleDashed size={11} />
                                      </span>
                                      <span className="otree-scen-name">
                                        {scenTitle}
                                      </span>
                                      <span className="otree-count tabular-nums">
                                        {members.length}
                                      </span>
                                    </div>
                                  )}
                                  {(open || !scen) && (
                                    <ul className="otree-branch">
                                      {members.map(expertRow)}
                                    </ul>
                                  )}
                                </li>
                              );
                            })}
                      </ul>
                    )}
                  </li>
                );
              })}
              {visibleOrgs.length === 0 && (
                <li className="otree-empty">没有匹配的专家</li>
              )}
            </ul>
          </div>
        </div>

        <div className="od-panel">
          {activeExpert ? (
            <>
              <header className="od-head">
                <div className="od-idrow">
                  <span className="od-alias">
                    {activeExpert.display_alias || activeExpert.alias}
                  </span>
                  <span className="od-kind">
                    {activeExpert.kind === "MGT" ? "管理岗" : "执行岗"}
                  </span>
                  <span className="od-id">{activeExpert.id}</span>
                  {activeOrg && <span className="od-org">{activeOrg.name}</span>}
                  {activeExpert.group && (
                    <span className="od-group">{activeExpert.group}</span>
                  )}
                </div>
                <h3 className="od-title">{activeExpert.title}</h3>
                <p className="od-mission">{activeExpert.display_mission}</p>
                {activeExpert.principle && (
                  <p className="od-principle">原则 · {activeExpert.principle}</p>
                )}
                <div className="od-stats tabular-nums">
                  <span>
                    <b>{activeTids.length}</b> 个任务场景
                  </span>
                  <span>
                    <b>{activeLute.length}</b> 个仓内技能
                  </span>
                  <span>
                    <b>{activeExpert.assigned_skills.length}</b> 个已归位技能
                  </span>
                  <span>
                    <b>{activeExpert.skills.length}</b> 项岗位能力
                  </span>
                </div>
              </header>

              {expertInfo.get(activeExpert.id)!.coverage.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">覆盖业务场景</div>
                  <div className="ot-chips">
                    {expertInfo.get(activeExpert.id)!.coverage.map((k) => {
                      const s = taxonomy.scenarios.find((x) => x.key === k);
                      return (
                        <span key={k} className="ot-chip">
                          {s ? `${s.letter} ${s.title}` : k}
                        </span>
                      );
                    })}
                  </div>
                </div>
              )}

              {activeExpert.skills.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    岗位能力（{activeExpert.skills.length}）
                  </div>
                  <div className="ot-chips">
                    {activeExpert.skills.map((s) => (
                      <span key={s} className="ot-chip">
                        {s}
                      </span>
                    ))}
                  </div>
                </div>
              )}

              {activeExpert.supply.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    技能供给（{activeExpert.supply.length}）
                  </div>
                  <div className="ot-supply">
                    {activeExpert.supply.map((s) => (
                      <code key={s} className="ot-supply-id">
                        {s}
                      </code>
                    ))}
                  </div>
                </div>
              )}

              {activeExpert.assigned_skills.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    已归位技能（{activeExpert.assigned_skills.length}）
                  </div>
                  <ul className="ot-assigned">
                    {activeExpert.assigned_skills.map((s) => (
                      <li key={s.name}>
                        <code>{s.name}</code>
                        {sceneLabel(taxonomy, s) && (
                          <span className="ot-scene">
                            {sceneLabel(taxonomy, s)}
                          </span>
                        )}
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              {activeLute.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    仓内技能（{activeLute.length}）
                  </div>
                  <div className="ot-chips">
                    {activeLute.map((s) => (
                      <Link
                        key={s.name}
                        href={localized(`/catalog/${s.name}`)}
                        className="ot-chip ot-chip-link"
                        title={s.description}
                      >
                        {s.name}
                      </Link>
                    ))}
                  </div>
                </div>
              )}

              {tidGroups.length > 0 && (
                <div className="ot-block">
                  <div className="ot-block-title">
                    任务场景（{tidGroups.length} 个工作流 · {activeTids.length} 个任务）
                  </div>
                  {tidGroups.map((g) => {
                    const open = isS2Open(g.s2);
                    return (
                      <div key={g.s2} className={`od-s2${open ? " open" : ""}`}>
                        <button
                          type="button"
                          className="od-s2-head"
                          onClick={() => toggleS2(g.s2)}
                        >
                          <ChevronRight size={13} className="otree-chev" />
                          <span className="od-s2-name" title={g.s2}>
                            {g.s2}
                          </span>
                          <span className="od-s2-count tabular-nums">
                            {g.total}
                          </span>
                        </button>
                        {open && (
                          <div className="od-s2-body">
                            {g.s3.map(([s3, tids]) => (
                              <div key={s3} className="od-s3">
                                <span className="od-s3-name" title={s3}>
                                  {s3}
                                </span>
                                <span className="od-tids">
                                  {tids.map((tid) => (
                                    <button
                                      key={tid}
                                      type="button"
                                      className="od-tid tabular-nums"
                                      title={`tid ${tid}`}
                                      onClick={() => setXpertTid(tid)}
                                    >
                                      {tid.slice(-6)}
                                    </button>
                                  ))}
                                </span>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </>
          ) : (
            <div className="empty-state">
              <h2>选择一位专家</h2>
              <p>从左侧组织架构树中选择专家，查看其能力、技能供给与任务场景覆盖。</p>
            </div>
          )}
        </div>
      </div>

      {xpertTid && (
        <XpertSkillDrawer tid={xpertTid} onClose={() => setXpertTid(null)} />
      )}
    </div>
  );
}
