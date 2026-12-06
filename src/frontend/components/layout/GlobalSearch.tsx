"use client";

import { useState, useEffect, useRef, useCallback } from "react";
import { useRouter } from "next/navigation";
import { useLocale } from "next-intl";
import { ArrowRight, Bot, Search, Store, Workflow } from "lucide-react";
import { api } from "@/lib/api";
import { TaxonomyData } from "@/lib/types";
import { withLocale } from "@/lib/locale-path";

type OmniHit = {
  key: string;
  kind: "skill" | "expert" | "scenario";
  title: string;
  subtitle: string;
  badge: string;
  href: string;
};

export function GlobalSearch() {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [hits, setHits] = useState<OmniHit[]>([]);
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);
  const [selectedIdx, setSelectedIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const router = useRouter();
  const locale = useLocale();
  const isEn = locale === "en";

  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        setOpen((prev) => !prev);
        setQuery("");
        setHits([]);
        setSelectedIdx(0);
      }
      if (e.key === "Escape" && open) {
        setOpen(false);
      }
    };
    window.addEventListener("keydown", handler);
    return () => window.removeEventListener("keydown", handler);
  }, [open]);

  useEffect(() => {
    if (open) {
      setTimeout(() => inputRef.current?.focus(), 30);
      if (!taxonomy) {
        api.getTaxonomy().then(setTaxonomy).catch(() => null);
      }
    }
  }, [open, taxonomy]);

  useEffect(() => {
    const q = query.trim();
    if (!q) {
      setHits([]);
      return;
    }
    const timer = setTimeout(async () => {
      const ql = q.toLowerCase();
      const nextHits: OmniHit[] = [];

      try {
        const mResp = await api.getMarketSkills({ search: q, page_size: 6 });
        for (const s of (mResp.data || []).slice(0, 6)) {
          nextHits.push({
            key: `skill:${s.id}`,
            kind: "skill",
            title: `${s.displayName} (${s.id})`,
            subtitle: s.summary.slice(0, 68),
            badge: s.category,
            href: `/catalog/${s.id}`,
          });
        }
      } catch {
        // Ignore transient API error
      }

      if (taxonomy) {
        const matchedExperts = taxonomy.experts
          .filter((e) =>
            [e.id, e.alias, e.display_alias, e.title, e.display_mission]
              .filter(Boolean)
              .some((v) => String(v).toLowerCase().includes(ql)),
          )
          .slice(0, 3);
        for (const exp of matchedExperts) {
          nextHits.push({
            key: `expert:${exp.id}`,
            kind: "expert",
            title: `${exp.display_alias || exp.alias} · ${exp.title}`,
            subtitle: exp.display_mission.slice(0, 68),
            badge: exp.id,
            href: "/catalog/org",
          });
        }

        const matchedScenarios = taxonomy.scenarios
          .filter(
            (sc) =>
              sc.title.toLowerCase().includes(ql) ||
              sc.subs.some((sub) => sub.title.toLowerCase().includes(ql)),
          )
          .slice(0, 2);
        for (const sc of matchedScenarios) {
          nextHits.push({
            key: `scenario:${sc.key}`,
            kind: "scenario",
            title: `${sc.letter} ${sc.title}`,
            subtitle: sc.subs.map((x) => x.title).join(" · ").slice(0, 68),
            badge: "Playbook",
            href: "/catalog/scenarios",
          });
        }
      }

      setHits(nextHits);
      setSelectedIdx(0);
    }, 180);
    return () => clearTimeout(timer);
  }, [query, taxonomy]);

  const navigate = useCallback(
    (href: string) => {
      setOpen(false);
      router.push(withLocale(locale, href));
    },
    [locale, router],
  );

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === "ArrowDown") {
      e.preventDefault();
      setSelectedIdx((i) => Math.min(i + 1, Math.max(hits.length - 1, 0)));
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      setSelectedIdx((i) => Math.max(i - 1, 0));
    } else if (e.key === "Enter" && hits[selectedIdx]) {
      navigate(hits[selectedIdx].href);
    } else if (e.key === "Escape") {
      setOpen(false);
    }
  };

  if (!open) return null;

  return (
    <div className="cmd-palette-backdrop" role="dialog" aria-modal="true" aria-label="全局搜索">
      <div className="cmd-palette-overlay" onClick={() => setOpen(false)} />
      <div className="cmd-palette-modal">
        <div className="cmd-palette-input-row">
          <Search size={16} strokeWidth={2} aria-hidden="true" />
          <input
            ref={inputRef}
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={handleKeyDown}
            placeholder={
              isEn
                ? "Search Sanbao skills, digital employees (AGT-XXX), or scenario playbooks..."
                : "BM25 全域搜索：技能 / Sanbao 数字员工（AGT-XXX）/ 场景方案..."
            }
            className="cmd-palette-input"
          />
          <kbd className="kbd-badge">ESC</kbd>
        </div>

        {hits.length > 0 ? (
          <div className="cmd-palette-list">
            {hits.map((item, i) => (
              <button
                key={item.key}
                type="button"
                onClick={() => navigate(item.href)}
                onMouseEnter={() => setSelectedIdx(i)}
                className={`cmd-palette-item ${i === selectedIdx ? "selected" : ""}`}
              >
                <div className="cmd-palette-item-main">
                  <span className="mono-id" style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                    {item.kind === "skill" ? (
                      <Store size={13} />
                    ) : item.kind === "expert" ? (
                      <Bot size={13} />
                    ) : (
                      <Workflow size={13} />
                    )}
                    {item.title}
                  </span>
                  <span className="cmd-palette-item-desc">{item.subtitle}</span>
                </div>
                <div className="cmd-palette-item-meta">
                  <span className="tag">{item.badge}</span>
                  <ArrowRight size={14} />
                </div>
              </button>
            ))}
          </div>
        ) : query.trim() ? (
          <div className="cmd-palette-empty">
            {isEn ? "No matching skills, experts, or scenarios" : "未找到匹配的技能、专家或场景"}
          </div>
        ) : (
          <div className="cmd-palette-empty">
            <div className="cmd-palette-shortcuts">
              <kbd className="kbd-badge">Cmd + K</kbd>
              <span>
                {isEn
                  ? "Search 81 Sanbao skills, 53 digital employees & 8 scenario playbooks"
                  : "检索 81 个 Sanbao 市场技能、53 位数字员工与 8 大场景方案 · Enter 直达"}
              </span>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
