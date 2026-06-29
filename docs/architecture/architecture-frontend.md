# Frontend Architecture

> 路特星链 frontend: Next.js 15, App Router, custom CSS design system.

## Component Tree

```
<AppShell>                             # lib/layout.py wrapper
├── <Topbar>                           # Fixed header: brand + search + hamburger
│   ├── Logo "路特星链"
│   ├── Search input (navigates to /catalog?search=)
│   └── Hamburger button (mobile)
├── <Sidebar>                          # Dark sidebar: nav via MAIN_NAV_ITEMS
│   └── NavLink[] (9 items, highlights via usePathname)
└── <main>                             # Page content slot
    ├── Home Page        /page.tsx
    ├── Catalog Pages    /catalog/...
    ├── Workflow Pages   /workflows/...
    ├── Graph Page       /graph/page.tsx
    ├── Diagnostic Page  /diagnostic/page.tsx
    ├── Roadmap Page     /roadmap/page.tsx
    ├── Ecosystem Report /ecosystem-report/page.tsx
    ├── Run Page         /run/page.tsx
    ├── Chat Page        /chat/page.tsx
    └── Report Detail    /reports/[id]/page.tsx
```

No shared UI primitive components exist (Button, Card, Tag rendered via CSS classes).

## Data Flow

```
api.ts (fetchAPI wrapper)  →  Component useEffect + useState  →  Render
         ↑                              |
   NEXT_PUBLIC_API_URL            Loading / Empty / Error states
   (default localhost:8000)        handled per-page
```

- **fetchAPI** wraps `fetch()`, appends query params, throws on non-2xx
- **No state management** (no Zustand/Redux) -- per-page useState/useEffect only
- **Single custom hook**: `useDebounce(value, delay=300)` for search inputs
- **Static preview data**: `lib/workflow-data.ts` for offline workflows/skills preview

## Route Map (12 pages)

| Route | File | Purpose |
|-------|------|---------|
| `/` | `app/page.tsx` | Home dashboard: hero, domain stats, biz cards |
| `/catalog` | `app/catalog/page.tsx` | Skill catalog: search + filter + paginated grid |
| `/catalog/[name]` | `app/catalog/[name]/page.tsx` | Skill detail: description, routes, compatibility |
| `/graph` | `app/graph/page.tsx` | D3 force-directed knowledge graph |
| `/workflows` | `app/workflows/page.tsx` | Workflow template browser |
| `/workflows/[id]` | `app/workflows/[id]/page.tsx` | Workflow detail: steps, edges, skill nodes |
| `/diagnostic` | `app/diagnostic/page.tsx` | Health check + batch validation report |
| `/roadmap` | `app/roadmap/page.tsx` | Project roadmap with phase timeline |
| `/ecosystem-report` | `app/ecosystem-report/page.tsx` | Ecosystem health metrics and stats |
| `/run` | `app/run/page.tsx` | Execution workspace: upload, run, review |
| `/reports/[id]` | `app/reports/[id]/page.tsx` | Execution report detail: verdict, evidence |
| `/chat` | `app/chat/page.tsx` | Chain conversation: route intent + multi-turn |

## Design System

**CSS Variables** (`globals.css`):

| Var | Value | Usage |
|-----|-------|-------|
| `--bg` | `#F6F6F6` | Page background |
| `--panel` | `#FFFFFF` | Card/panel background |
| `--ink` | `#111827` | Primary text |
| `--ink-2` | `#374151` | Secondary text |
| `--muted` | `#6B7280` | Muted text |
| `--line` | `#E5E7EB` | Borders |
| `--accent` | `#1E40AF` | Primary accent |
| `--nav-bg` | `#0F172A` | Sidebar background |
| `--nav-text` | `#94A3B8` | Sidebar text |
| `--nav-highlight` | `#3B82F6` | Active nav item |

**Font**: `"PingFang SC", "Microsoft YaHei", "Noto Sans SC", system-ui, ...` (Chinese-first)

**Layout**: fixed topbar (52px) + sticky dark sidebar (220px) + scrollable content (max-width 1200px)

**Responsive Breakpoints**:
- **1024px**: Grids collapse to 2 columns, sidebar shrinks to icon-only
- **768px**: Sidebar becomes off-canvas overlay, hamburger visible, grids to 1 column

**Key CSS classes**: `.btn-primary`, `.btn-secondary`, `.filter-bar`, `.filter-pill`, `.skill-grid`, `.skill-card`, `.hub-grid`, `.page-header`, `.empty-state`, `.skeleton`

## Key Patterns

- **Loading state**: Skeleton cards (`Array.from({ length: 9 })`) in grids; spinner text for graph
- **Empty state**: Centered card with message + clear filters button
- **Error state**: Inline error display with retry button (graph page)
- **Search debounce**: 300ms via `useDebounce` hook, applied to catalog search
- **Client-side filtering**: Graph page filters nodes/edges by domain and search query
- **Data refresh**: `useCallback` wrapping fetch + `useEffect` on dependency array
- **Cancellation**: `useEffect` cleanup via `cancelled` flag (graph page)

## File Structure

```
lib/
├── api.ts           # fetchAPI wrapper + 18 endpoint methods
├── types.ts         # 15 TypeScript interfaces
├── constants.ts     # 5 exports: colors, labels, nav items
├── hooks.ts         # useDebounce
└── workflow-data.ts # static preview data
app/
├── layout.tsx       # Root layout + AppShell
├── globals.css      # Design system + all component styles
├── page.tsx         # Home
├── catalog/         # 2 pages (list + detail)
├── workflows/       # 2 pages (list + detail)
├── graph/           # 1 page
├── diagnostic/      # 1 page
├── roadmap/         # 1 page
├── ecosystem-report/ # 1 page
├── run/             # 1 page
├── chat/            # 1 page
└── reports/         # 1 dynamic page
components/layout/
├── AppShell.tsx
├── Topbar.tsx
└── Sidebar.tsx
```
