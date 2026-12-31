"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import type { ReactNode } from "react";
import { NAV } from "@/lib/nav";
import { useWorkspace } from "./WorkspaceProvider";

export function Shell({ children }: { children: ReactNode }) {
  const pathname = usePathname();
  const { workspace, exportWorkbook, error } = useWorkspace();

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand">
          Atelier Mochi
          <strong>Management Platform</strong>
        </div>
        <nav className="nav">
          {NAV.map((group) => (
            <div className="nav-group" key={group.group}>
              <div className="nav-label">{group.group}</div>
              {group.items.map((item) =>
                item.available ? (
                  <Link key={item.href} href={item.href} className={pathname === item.href ? "active" : ""}>
                    {item.label}
                  </Link>
                ) : (
                  <span key={item.href} className="soon" style={{ display: "block", padding: "7px 10px" }}>
                    {item.label} · not yet available
                  </span>
                ),
              )}
            </div>
          ))}
        </nav>
      </aside>
      <main className="main">
        <div className="topbar">
          <div>
            <div className="muted">V3 v1.1 · {workspace ? workspace.sourceFilename : "No workbook loaded"}</div>
          </div>
          <div className="actions">
            <button className="btn" disabled={!workspace} onClick={() => exportWorkbook().catch((err) => alert(err.message))}>
              Export to Excel
            </button>
          </div>
        </div>
        {error ? <div className="banner error">{error}</div> : null}
        {children}
      </main>
    </div>
  );
}
