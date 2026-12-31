"use client";

import type { ReactNode } from "react";
import { useWorkspace } from "./WorkspaceProvider";

export function NeedWorkbook({ children }: { children: ReactNode }) {
  const { loading, workspace, loadTemplate } = useWorkspace();
  if (loading) return <div className="empty">Loading workspace…</div>;
  if (!workspace) {
    return (
      <div className="card">
        <h1>Load a V3 v1.1 workbook</h1>
        <p className="lede">Import a DEMO or Production workbook, or start from a bundled template. Changes persist after reload.</p>
        <div className="actions" style={{ marginTop: 16 }}>
          <button className="btn" onClick={() => loadTemplate("demo")}>Load DEMO workbook</button>
          <button className="btn secondary" onClick={() => loadTemplate("production")}>Start Production project</button>
        </div>
      </div>
    );
  }
  return <>{children}</>;
}
