"use client";
import { Topbar } from "./Topbar";
import { GlobalSearch } from "./GlobalSearch";
// Initialize client-side error logging
import "@/lib/error-logger";

export function AppShell({ children }: { children: React.ReactNode }) {
  return (
    <>
      <Topbar />
      <GlobalSearch />
      <div className="layout">
        <main className="content">{children}</main>
      </div>
    </>
  );
}
