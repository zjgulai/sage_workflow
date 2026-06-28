import Link from "next/link";

const navItems = [
  { href: "/", label: "总览" },
  { href: "/app", label: "驾驶舱" },
  { href: "/app/workflows", label: "工作流" },
  { href: "/app/skills", label: "Skill 资产库" }
] as const;

export function AppShell({
  eyebrow,
  title,
  children
}: Readonly<{
  eyebrow: string;
  title: string;
  children: React.ReactNode;
}>) {
  return (
    <main className="app-frame">
      <aside className="app-sidebar">
        <Link className="app-brand" href="/" aria-label="Lute Starlink">
          <span>路</span>
          <strong>Lute Starlink</strong>
          <small>跨境 Skill 图谱</small>
        </Link>
        <nav aria-label="应用导航">
          {navItems.map((item) => (
            <Link href={item.href} key={item.href}>
              {item.label}
            </Link>
          ))}
        </nav>
        <div className="sidebar-ledger">
          <span>当前事实源</span>
          <strong>layout/skills_structure.csv</strong>
          <small>路由规则、Skill 入库和图谱关系保持只读展示。</small>
        </div>
      </aside>

      <section className="app-main">
        <header className="app-topbar">
          <div>
            <p className="eyebrow">{eyebrow}</p>
            <h1>{title}</h1>
          </div>
          <div className="sync-badge">
            <span>实时数据</span>
            <strong>FastAPI /api</strong>
          </div>
        </header>
        {children}
      </section>
    </main>
  );
}
