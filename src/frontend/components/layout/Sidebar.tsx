"use client";
import Link from "next/link";
import { usePathname } from "next/navigation";
import { MAIN_NAV_ITEMS } from "@/lib/constants";

export function Sidebar({ open, onNavigate }: { open?: boolean; onNavigate?: () => void }) {
  const pathname = usePathname();

  return (
    <aside className={`sidebar${open ? " open" : ""}`}>
      <div className="sb-top">
        <div className="sb-section">
          <p className="sb-label">主导航</p>
          <div className="sb-links">
            {MAIN_NAV_ITEMS.map((item) => (
              <Link
                key={item.href}
                href={item.href}
                className={pathname === item.href ? "active" : ""}
                onClick={onNavigate}
              >
                <span className="sbl-text">{item.label}</span>
              </Link>
            ))}
          </div>
        </div>
      </div>
    </aside>
  );
}
