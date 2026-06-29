"use client";
import { useState, useEffect } from "react";
import { useRouter, usePathname } from "next/navigation";
import Link from "next/link";
import { useLocale, useTranslations } from "next-intl";

export function Topbar({ onToggleSidebar }: { onToggleSidebar?: () => void }) {
  const [search, setSearch] = useState("");
  const [user, setUser] = useState<any>(null);
  const router = useRouter();
  const locale = useLocale();
  const t = useTranslations("common");
  const pathname = usePathname();

  useEffect(() => {
    try {
      const stored = localStorage.getItem("lute_user");
      if (stored) setUser(JSON.parse(stored));
    } catch {}
  }, []);

  const handleSearch = (e: React.KeyboardEvent) => {
    if (e.key === "Enter" && search.trim()) {
      router.push(`/catalog?search=${encodeURIComponent(search.trim())}`);
    }
  };

  const handleLogout = () => {
    localStorage.removeItem("lute_token");
    localStorage.removeItem("lute_user");
    setUser(null);
  };

  const switchLocale = (newLocale: string) => {
    // Remove current locale prefix and add new one
    const pathWithoutLocale = pathname.replace(/^\/(zh|en)/, "") || "/";
    const newPath = `/${newLocale}${pathWithoutLocale}`;
    router.push(newPath);
  };

  return (
    <header className="topbar">
      <button className="hamburger" onClick={onToggleSidebar} aria-label={t("nav.toggle") || "Menu"} aria-expanded={false}>
        <span></span><span></span><span></span>
      </button>
      <Link href="/" className="brand">
        <span className="brand-icon">⭐</span>
        <span className="brand-name">路特星链</span>
      </Link>
      <div className="topbar-right">
        <button
          className="topbar-lang-btn"
          onClick={() => switchLocale(locale === "zh" ? "en" : "zh")}
          style={{
            padding: "4px 8px",
            background: "var(--bg)",
            border: "1px solid var(--line)",
            borderRadius: "var(--r-md)",
            fontSize: 12,
            cursor: "pointer",
            fontWeight: 600,
            color: "var(--ink-2)",
            whiteSpace: "nowrap",
          }}
        >
          {locale === "zh" ? "EN" : "中文"}
        </button>
        <input
          className="topbar-search"
          placeholder="搜索 Skill / 能力..."
          aria-label="搜索"
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          onKeyDown={handleSearch}
        />
        <Link href="/catalog" className="topbar-cta">星链广场 →</Link>
        <div style={{ marginLeft: 4, display: "flex", alignItems: "center" }}>
          {user ? (
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <span style={{ fontSize: 12, color: "var(--ink-2)" }}>{user.display_name || user.username}</span>
              <button onClick={handleLogout} style={{ fontSize: 11, color: "var(--muted)", background: "none", border: "none", cursor: "pointer" }}>
                {t("logout")}
              </button>
            </div>
          ) : (
            <Link href="/login" style={{ fontSize: 12, color: "var(--accent)", fontWeight: 600 }}>
              {t("login")}
            </Link>
          )}
        </div>
      </div>
    </header>
  );
}
