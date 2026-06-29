"use client";
import { useState, useEffect, useRef, useCallback } from "react";
import { useRouter } from "next/navigation";
import { api } from "@/lib/api";

export function GlobalSearch() {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [results, setResults] = useState<any[]>([]);
  const [selectedIdx, setSelectedIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const router = useRouter();

  // Cmd+K / Ctrl+K to toggle
  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key === "k") {
        e.preventDefault();
        setOpen(prev => !prev);
        setQuery(""); setResults([]); setSelectedIdx(0);
      }
      if (e.key === "Escape" && open) { setOpen(false); }
    };
    window.addEventListener("keydown", handler);
    return () => window.removeEventListener("keydown", handler);
  }, [open]);

  // Auto-focus input when opened
  useEffect(() => {
    if (open) setTimeout(() => inputRef.current?.focus(), 50);
  }, [open]);

  // Debounced search
  useEffect(() => {
    if (!query.trim()) { setResults([]); return; }
    const timer = setTimeout(async () => {
      try {
        const res: any = await api.getSkills({ search: query, page_size: 8 });
        setResults(res.data || []);
        setSelectedIdx(0);
      } catch { setResults([]); }
    }, 200);
    return () => clearTimeout(timer);
  }, [query]);

  const navigate = useCallback((skillName: string) => {
    setOpen(false);
    router.push(`/catalog/${skillName}`);
  }, [router]);

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === "ArrowDown") { e.preventDefault(); setSelectedIdx(i => Math.min(i + 1, results.length - 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setSelectedIdx(i => Math.max(i - 1, 0)); }
    else if (e.key === "Enter" && results[selectedIdx]) { navigate(results[selectedIdx].name); }
    else if (e.key === "Escape") { setOpen(false); }
  };

  if (!open) return null;

  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 300, display: "flex", alignItems: "flex-start", justifyContent: "center", paddingTop: "15vh" }}>
      {/* Backdrop */}
      <div style={{ position: "absolute", inset: 0, background: "rgba(0,0,0,0.4)" }} onClick={() => setOpen(false)} />
      {/* Modal */}
      <div style={{ position: "relative", width: 560, maxWidth: "90vw", background: "var(--panel)", borderRadius: "var(--r-xl)", boxShadow: "var(--shadow-lg)", overflow: "hidden" }}>
        <input
          ref={inputRef}
          value={query}
          onChange={e => setQuery(e.target.value)}
          onKeyDown={handleKeyDown}
          placeholder="搜索 Skill / 页面 / 能力..."
          style={{ width: "100%", padding: "16px 20px", fontSize: 16, border: "none", outline: "none", borderBottom: "1px solid var(--line)", background: "transparent", color: "var(--ink)" }}
        />
        {results.length > 0 ? (
          <div style={{ maxHeight: 400, overflow: "auto" }}>
            {results.map((s, i) => (
              <div key={s.name}
                onClick={() => navigate(s.name)}
                onMouseEnter={() => setSelectedIdx(i)}
                style={{
                  padding: "12px 20px", cursor: "pointer", display: "flex", alignItems: "center", gap: 12,
                  background: i === selectedIdx ? "var(--accent-light)" : "transparent",
                  borderBottom: "1px solid var(--line)",
                }}>
                <div style={{ width: 32, height: 32, borderRadius: "var(--r-md)", background: "var(--accent)", color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 800, fontSize: 12, flexShrink: 0 }}>
                  {s.name.slice(0,2).toUpperCase()}
                </div>
                <div style={{ flex: 1 }}>
                  <div style={{ fontWeight: 700, fontSize: 14 }}>{s.name}</div>
                  <div style={{ fontSize: 12, color: "var(--muted)" }}>{(s.quick_tip || s.description || "").slice(0, 60)}</div>
                </div>
                <span className="tag">{s.business_domain}</span>
              </div>
            ))}
          </div>
        ) : query.trim() ? (
          <div style={{ padding: 40, textAlign: "center", color: "var(--muted)", fontSize: 14 }}>未找到匹配的 Skill</div>
        ) : (
          <div style={{ padding: 40, textAlign: "center", color: "var(--muted)", fontSize: 13 }}>
            <div style={{ marginBottom: 12, fontSize: 40 }}>⌘K</div>
            输入关键词搜索 Skill<br/>按 ↑↓ 选择 · Enter 打开 · Esc 关闭
          </div>
        )}
      </div>
    </div>
  );
}
