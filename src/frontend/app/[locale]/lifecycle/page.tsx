"use client";
import { useEffect, useMemo, useState } from "react";
import { api } from "@/lib/api";
import { LifecycleData, LifecycleItem, LifecycleStage, RoutingBenchData } from "@/lib/types";
import { COMPLEXITY_LABELS } from "@/lib/constants";

const STAGE_META: Record<LifecycleStage, { title: string; hint: string; color: string }> = {
  incubation: { title: "孵化中", hint: "under_review_skill/ · 试跑与迭代，未达晋升门槛", color: "var(--brass-gold)" },
  production: { title: "正式目录", hint: "skills/ · 通过评估，可被路由调用", color: "var(--accent)" },
  archive: { title: "已归档", hint: "archive/ · 退役留底，不再路由", color: "var(--storm-gray)" },
};
const STAGE_ORDER: LifecycleStage[] = ["incubation", "production", "archive"];

function missingFlags(item: LifecycleItem): string[] {
  const flags: string[] = [];
  if (item.missing_skill_md) flags.push("缺 SKILL.md");
  else {
    if (!item.has_readme) flags.push("缺 README");
    if (!item.has_manifest) flags.push("缺 manifest");
  }
  return flags;
}

export default function LifecyclePage() {
  const [data, setData] = useState<LifecycleData | null>(null);
  const [routing, setRouting] = useState<RoutingBenchData | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    api.getLifecycle()
      .then(setData)
      .catch((e) => setError(e instanceof Error ? e.message : "加载失败"));
    api.getLifecycleRouting()
      .then(setRouting)
      .catch(() => setRouting(null));
  }, []);

  const grouped = useMemo(() => {
    const map: Record<LifecycleStage, LifecycleItem[]> = { incubation: [], production: [], archive: [] };
    (data?.items ?? []).forEach((item) => map[item.stage]?.push(item));
    return map;
  }, [data]);

  if (error) {
    return (
      <>
        <div className="page-header"><h1>Skill 生命周期</h1></div>
        <div className="error-state-panel"><p>{error}</p></div>
      </>
    );
  }
  if (!data) {
    return (
      <>
        <div className="page-header"><h1>Skill 生命周期</h1></div>
        <p className="lead">加载中…</p>
      </>
    );
  }

  return (
    <>
      <div className="page-header">
        <h1>Skill 生命周期</h1>
        <p className="lead">
          每个 Skill 从孵化到退役的当前位置。规范见 docs/workflows/skill-lifecycle-workflow.md。
        </p>
      </div>

      <div className="lc-pipeline">
        {STAGE_ORDER.map((stage, i) => (
          <div key={stage} className="lc-pipe-step">
            {i > 0 && <span className="lc-pipe-arrow">→</span>}
            <div className="lc-pipe-card" style={{ borderTopColor: STAGE_META[stage].color }}>
              <strong className="tabular-nums">{data.counts[stage]}</strong>
              <span>{STAGE_META[stage].title}</span>
            </div>
          </div>
        ))}
      </div>

      {routing?.available && (
        <section className="lc-stage">
          <div className="lc-stage-head">
            <h2>路由基准</h2>
            <span className="lc-count tabular-nums">{routing.n_cases} 例</span>
            <p className="lc-hint">
              最近一次词法路由评测{routing.run_file ? `（${routing.run_file}）` : ""} ·
              命中率越高说明 description 越能把查询路由到正确 skill
            </p>
          </div>
          <div className="lc-grid">
            <div className="lc-card">
              <div className="lc-card-top">
                <span className="lc-name">hit@1</span>
                <span className="lc-badge">{routing.hit_at_1 != null ? `${(routing.hit_at_1 * 100).toFixed(1)}%` : "—"}</span>
              </div>
              <p className="lc-desc">
                hit@3 {(routing.hit_at_3 != null ? `${(routing.hit_at_3 * 100).toFixed(1)}%` : "—")} ·
                hit@5 {(routing.hit_at_5 != null ? `${(routing.hit_at_5 * 100).toFixed(1)}%` : "—")} ·
                MRR {routing.mrr ?? "—"} · 误吸 {(routing.avoid_leak_rate != null ? `${(routing.avoid_leak_rate * 100).toFixed(1)}%` : "—")}
              </p>
              {routing.diff && (
                <p className="lc-desc">
                  较上次：修复 {routing.diff.fixed.length} · 回归 {routing.diff.regressed.length}
                  {routing.diff_vs ? `（vs ${routing.diff_vs}）` : ""}
                </p>
              )}
            </div>
            {(routing.n_misses ?? 0) > 0 && (
              <div className="lc-card">
                <div className="lc-card-top">
                  <span className="lc-name">未命中 {routing.n_misses} 例</span>
                </div>
                <p className="lc-desc">
                  {(routing.misses ?? []).slice(0, 8).map((m) => (
                    <span key={m.query} style={{ display: "block" }}>
                      「{m.query.slice(0, 40)}」→ 期望 {m.expected}
                      {m.rank ? `（第${m.rank}位）` : "（未进top10）"}
                    </span>
                  ))}
                  {(routing.n_misses ?? 0) > 8 && <span>…等 {routing.n_misses} 例</span>}
                </p>
              </div>
            )}
          </div>
        </section>
      )}

      {STAGE_ORDER.map((stage) => {
        const items = grouped[stage];
        if (items.length === 0) return null;
        const meta = STAGE_META[stage];
        return (
          <section key={stage} className="lc-stage">
            <div className="lc-stage-head">
              <h2><span className="lc-dot" style={{ background: meta.color }} />{meta.title}</h2>
              <span className="lc-count tabular-nums">{items.length}</span>
              <p className="lc-hint">{meta.hint}</p>
            </div>
            <div className="lc-grid">
              {items.map((item) => {
                const flags = missingFlags(item);
                return (
                  <div key={item.path} className={`lc-card${item.missing_skill_md ? " lc-card-bad" : ""}`}>
                    <div className="lc-card-top">
                      <span className="lc-name" title={item.path}>{item.name}</span>
                      {item.complexity && (
                        <span className="lc-badge">{COMPLEXITY_LABELS[item.complexity] || item.complexity}</span>
                      )}
                    </div>
                    <p className="lc-desc">{item.description || "（无描述）"}</p>
                    {flags.length > 0 && (
                      <div className="lc-flags">
                        {flags.map((f) => <span key={f} className="lc-flag">{f}</span>)}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </section>
        );
      })}
    </>
  );
}
