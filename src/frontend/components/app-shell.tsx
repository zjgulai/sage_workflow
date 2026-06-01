import Link from "next/link";

const navItems = [
  { href: "/", label: "Landing" },
  { href: "/app", label: "Command" },
  { href: "/app/workflows", label: "Workflows" },
  { href: "/app/skills", label: "Skills" }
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
        <Link className="app-brand" href="/">
          <span>CB</span>
          <strong>Growth OS</strong>
        </Link>
        <nav aria-label="Application navigation">
          {navItems.map((item) => (
            <Link href={item.href} key={item.href}>
              {item.label}
            </Link>
          ))}
        </nav>
        <div className="sidebar-ledger">
          <span>Source of truth</span>
          <strong>layout/skills_structure.csv</strong>
          <small>Routing rules stay read-only in MVP.</small>
        </div>
      </aside>

      <section className="app-main">
        <header className="app-topbar">
          <div>
            <p className="eyebrow">{eyebrow}</p>
            <h1>{title}</h1>
          </div>
          <div className="sync-badge">
            <span>API contract</span>
            <strong>FastAPI /api</strong>
          </div>
        </header>
        {children}
      </section>
    </main>
  );
}
