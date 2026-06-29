"use client";
import { useState } from "react";
import { useRouter } from "next/navigation";
import Link from "next/link";

export function Topbar({ onToggleSidebar }: { onToggleSidebar?: () => void }) {
  const [search, setSearch] = useState("");
  const router = useRouter();

  const handleSearch = (e: React.KeyboardEvent) => {
    if (e.key === "Enter" && search.trim()) {
      router.push(`/catalog?search=${encodeURIComponent(search.trim())}`);
    }
  };

  return (
    <header className="topbar">
      <button className="hamburger" onClick={onToggleSidebar} aria-label="菜单" aria-expanded={false}>
        <span></span><span></span><span></span>
      </button>
      <Link href="/" className="brand">
        <span className="brand-icon">⭐</span>
        <span className="brand-name">路特星链</span>
      </Link>
      <div className="topbar-right">
        <input
          className="topbar-search"
          placeholder="搜索 Skill / 能力..."
          aria-label="搜索"
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          onKeyDown={handleSearch}
        />
        <Link href="/catalog" className="topbar-cta">星链广场 →</Link>
      </div>
    </header>
  );
}
