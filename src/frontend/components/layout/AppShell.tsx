"use client";
import { useState, useCallback } from "react";
import { Topbar } from "./Topbar";
import { Sidebar } from "./Sidebar";
import { GlobalSearch } from "./GlobalSearch";
// Initialize client-side error logging
import "@/lib/error-logger";

export function AppShell({ children }: { children: React.ReactNode }) {
  const [sidebarOpen, setSidebarOpen] = useState(false);

  const toggleSidebar = useCallback(() => {
    setSidebarOpen((prev) => !prev);
  }, []);

  const closeSidebar = useCallback(() => {
    setSidebarOpen(false);
  }, []);

  return (
    <>
      <Topbar onToggleSidebar={toggleSidebar} />
      <GlobalSearch />
      {/* Mobile overlay */}
      {sidebarOpen && (
        <div className="sidebar-overlay" onClick={closeSidebar} aria-hidden="true" />
      )}
      <div className="layout">
        <Sidebar open={sidebarOpen} onNavigate={closeSidebar} />
        <main className="content">{children}</main>
      </div>
    </>
  );
}
