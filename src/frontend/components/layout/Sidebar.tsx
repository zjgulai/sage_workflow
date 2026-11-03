"use client";
import Link from "next/link";
import { usePathname } from "next/navigation";
import { useLocale } from "next-intl";
import { MAIN_NAV_ITEMS } from "@/lib/constants";
import { withLocale, withoutLocale } from "@/lib/locale-path";

export function Sidebar({ open, onNavigate }: { open?: boolean; onNavigate?: () => void }) {
  const pathname = usePathname();
  const locale = useLocale();
  const currentPath = withoutLocale(pathname);
  const localized = (href: string) => withLocale(locale, href);

  return (
    <aside className={`sidebar${open ? " open" : ""}`}>
      <div className="sb-top">
        <div className="sb-section">
          <p className="sb-label">主导航</p>
          <div className="sb-links">
            {MAIN_NAV_ITEMS.map((item) => (
              <Link
                key={item.href}
                href={localized(item.href)}
                className={currentPath === item.href ? "active" : ""}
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
            <Link href={localized("/catalog?domain=Skill管理")} className={currentPath.includes("catalog") && pathname.includes("Skill") ? "active" : ""}>
              <span className="sbl-text">创建 Skill</span>
            </Link>
            <Link href={localized("/diagnostic")} className={currentPath === "/diagnostic" ? "active" : ""}>
              <span className="sbl-text">评估 Skill</span>
            </Link>
            <Link href={localized("/run")} className={currentPath === "/run" ? "active" : ""}>
              <span className="sbl-text">执行工作流</span>
            </Link>
            <Link href={localized("/market")} className={currentPath === "/market" ? "active" : ""}>
              <span className="sbl-text">Skill 市场</span>
            </Link>
          </div>
        </div>
      </div>
    </aside>
  );
}
