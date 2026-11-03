"use client";
import { useState, useEffect, useRef, useCallback } from "react";
import { useRouter } from "next/navigation";
import { useLocale } from "next-intl";
import { ArrowRight, Search } from "lucide-react";
import { api } from "@/lib/api";
import { withLocale } from "@/lib/locale-path";

export function GlobalSearch() {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [results, setResults] = useState<any[]>([]);
  const [selectedIdx, setSelectedIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const router = useRouter();
  const locale = useLocale();

  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        setOpen((prev) => !prev);
        setQuery("");
        setResults([]);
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
    if (open) setTimeout(() => inputRef.current?.focus(), 40);
  }, [open]);

  useEffect(() => {
    if (!query.trim()) {
      setResults([]);
      return;
    }
    const timer = setTimeout(async () => {
      try {
        const res: any = await api.getSkills({ search: query, page_size: 8 });
        setResults(res.data || []);
        setSelectedIdx(0);
      } catch {
        setResults([]);
      }
    }, 200);
    return () => clearTimeout(timer);
  }, [query]);

  const navigate = useCallback(
    (skillName: string) => {
      setOpen(false);
      router.push(withLocale(locale, `/catalog/${skillName}`));
    },
    [locale, router]
  );

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === "ArrowDown") {
      e.preventDefault();
      setSelectedIdx((i) => Math.min(i + 1, results.length - 1));
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      setSelectedIdx((i) => Math.max(i - 1, 0));
    } else if (e.key === "Enter" && results[selectedIdx]) {
      navigate(results[selectedIdx].name);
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
            placeholder="搜索 Skill 标识符、业务域或能力描述..."
            className="cmd-palette-input"
          />
          <kbd className="kbd-badge">ESC</kbd>
        </div>
        {results.length > 0 ? (
          <div className="cmd-palette-list">
            {results.map((s, i) => (
              <button
                key={s.name}
                type="button"
                onClick={() => navigate(s.name)}
                onMouseEnter={() => setSelectedIdx(i)}
                className={`cmd-palette-item ${i === selectedIdx ? "selected" : ""}`}
              >
                <div className="cmd-palette-item-main">
                  <span className="mono-id">{s.name}</span>
                  <span className="cmd-palette-item-desc">
                    {(s.quick_tip || s.description || "").slice(0, 68)}
                  </span>
                </div>
                <div className="cmd-palette-item-meta">
                  <span className="tag">{s.business_domain}</span>
                  <ArrowRight size={14} />
                </div>
              </button>
            ))}
          </div>
        ) : query.trim() ? (
          <div className="cmd-palette-empty">未找到匹配的 Skill</div>
        ) : (
          <div className="cmd-palette-empty">
            <div className="cmd-palette-shortcuts">
              <kbd className="kbd-badge">Cmd + K</kbd>
              <span>输入关键词快速检索 81 个生产级 Skill · 上下键选择 · Enter 跳转</span>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
