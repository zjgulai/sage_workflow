"use client";
import Link from "next/link";
import { usePathname } from "next/navigation";
import { useLocale } from "next-intl";
import { LayoutGrid, ListTree, Network, Workflow } from "lucide-react";
import { withLocale, withoutLocale } from "@/lib/locale-path";

const TABS = [
  { href: "/catalog", label: "技能目录", icon: LayoutGrid },
  { href: "/catalog/org", label: "组织架构", icon: Network },
  { href: "/catalog/tasks", label: "任务场景", icon: ListTree },
  { href: "/catalog/scenarios", label: "场景方案", icon: Workflow },
];

export default function CatalogTabs() {
  const pathname = usePathname();
  const locale = useLocale();
  const current = withoutLocale(pathname);
  const localized = (href: string) => withLocale(locale, href);

  return (
    <nav className="cat-tabs" aria-label="业务场景子目录">
      {TABS.map(({ href, label, icon: Icon }) => {
        const active = href === "/catalog" ? current === "/catalog" : current.startsWith(href);
        return (
          <Link
            key={href}
            href={localized(href)}
            className={`cat-tab${active ? " active" : ""}`}
            aria-current={active ? "page" : undefined}
          >
            <Icon size={14} strokeWidth={2} />
            {label}
          </Link>
        );
      })}
    </nav>
  );
}
