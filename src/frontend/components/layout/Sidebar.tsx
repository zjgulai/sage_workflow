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

        <div className="sb-section">
          <p className="sb-label">快捷操作</p>
          <div className="sb-links">
            <Link href="/catalog?domain=Skill管理" className={pathname.includes("catalog") && pathname.includes("Skill") ? "active" : ""}>
              <span className="sbl-text">创建 Skill</span>
            </Link>
            <Link href="/diagnostic" className={pathname === "/diagnostic" ? "active" : ""}>
              <span className="sbl-text">评估 Skill</span>
            </Link>
            <Link href="/run" className={pathname === "/run" ? "active" : ""}>
              <span className="sbl-text">执行工作流</span>
            </Link>
            <Link href="/market" className={pathname === "/market" ? "active" : ""}>
              <span className="sbl-text">Skill 市场</span>
            </Link>
          </div>
        </div>
      </div>
    </aside>
  );
}
