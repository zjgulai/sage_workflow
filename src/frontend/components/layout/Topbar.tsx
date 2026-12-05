"use client";

import { useEffect, useState } from "react";
import Link from "next/link";
import { useLocale, useTranslations } from "next-intl";
import { usePathname, useRouter } from "next/navigation";
import { LogOut, Menu, Search, Waypoints, X } from "lucide-react";
import { MAIN_NAV_ITEMS } from "@/lib/constants";
import { withLocale, withoutLocale } from "@/lib/locale-path";

export function Topbar() {
  const [search, setSearch] = useState("");
  const [user, setUser] = useState<any>(null);
  const [menuOpen, setMenuOpen] = useState(false);
  const router = useRouter();
  const pathname = usePathname();
  const locale = useLocale();
  const t = useTranslations("common");
  const currentPath = withoutLocale(pathname);
  const localized = (href: string) => withLocale(locale, href);

  useEffect(() => {
    try {
      const stored = localStorage.getItem("lute_user");
      if (stored) setUser(JSON.parse(stored));
    } catch {}
  }, []);

  const isActive = (href: string) => {
    if (href === "/") return currentPath === "/";
    return currentPath === href || currentPath.startsWith(`${href}/`);
  };

  const handleSearch = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === "Enter" && search.trim()) {
      router.push(localized(`/catalog?search=${encodeURIComponent(search.trim())}`));
      setMenuOpen(false);
    }
  };

  const switchLocale = (newLocale: string) => {
    router.push(withLocale(newLocale, currentPath));
    setMenuOpen(false);
  };

  const handleLogout = () => {
    localStorage.removeItem("lute_token");
    localStorage.removeItem("lute_user");
    setUser(null);
  };

  return (
    <header className="topbar">
      <div className="topbar-inner">
        <Link href={localized("/")} className="brand" onClick={() => setMenuOpen(false)}>
          <span className="brand-mark" aria-hidden="true">
            <Waypoints size={17} strokeWidth={2.1} />
          </span>
          <span className="brand-name">Sage Store Workflow</span>
        </Link>

        <nav className="topbar-nav" aria-label="主导航">
          {MAIN_NAV_ITEMS.map((item) => (
            <Link key={item.href} href={localized(item.href)} className={isActive(item.href) ? "active" : ""}>
              {item.label}
            </Link>
          ))}
          <Link href={localized("/market")} className={isActive("/market") ? "active" : ""}>
            市场
          </Link>
        </nav>

        <div className="topbar-actions">
          <label className="topbar-search-wrap">
            <Search size={14} strokeWidth={2} aria-hidden="true" />
            <input
              className="topbar-search"
              placeholder="搜索 Skill 或按 Cmd+K"
              aria-label="搜索 Skill 或工作流"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              onKeyDown={handleSearch}
            />
          </label>
          <Link href={localized("/run")} className="topbar-cta">
            运行工作流
          </Link>
          <button
            className="topbar-lang-btn"
            onClick={() => switchLocale(locale === "zh" ? "en" : "zh")}
            type="button"
          >
            {locale === "zh" ? "EN" : "中文"}
          </button>
          {user ? (
            <button className="topbar-user-btn" onClick={handleLogout} type="button" title={t("logout")}>
              <span>{user.display_name || user.username}</span>
              <LogOut size={14} strokeWidth={2} aria-hidden="true" />
            </button>
          ) : (
            <Link href={localized("/login")} className="topbar-login-link">
              {t("login")}
            </Link>
          )}
          <button
            className="topbar-menu"
            onClick={() => setMenuOpen((open) => !open)}
            type="button"
            aria-label={menuOpen ? "关闭导航" : "打开导航"}
            aria-expanded={menuOpen}
          >
            {menuOpen ? <X size={18} strokeWidth={2} /> : <Menu size={18} strokeWidth={2} />}
          </button>
        </div>
      </div>

      {menuOpen && (
        <div className="mobile-nav-panel">
          <div className="mobile-nav-grid">
            {MAIN_NAV_ITEMS.map((item) => (
              <Link
                key={item.href}
                href={localized(item.href)}
                className={isActive(item.href) ? "active" : ""}
                onClick={() => setMenuOpen(false)}
              >
                {item.label}
              </Link>
            ))}
            <Link
              href={localized("/market")}
              className={isActive("/market") ? "active" : ""}
              onClick={() => setMenuOpen(false)}
            >
              Skill 市场
            </Link>
          </div>
        </div>
      )}
    </header>
  );
}
