"use client";

import { useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";

export default function Page() {
  const { workspace, loadTemplate, importFile, exportWorkbook } = useWorkspace();
  const [message, setMessage] = useState<string | null>(null);
  return (
    <>
      <h1>Import / Export</h1>
      <p className="lede">Import reads editable DATA inputs only. Export writes those inputs back into the compatible source workbook and leaves every formula intact.</p>
      {message ? <div className="banner info">{message}</div> : null}
      <section className="card">
        <strong>Load or import</strong>
        <div className="actions" style={{ marginTop: 12 }}>
          <button className="btn" onClick={() => loadTemplate("demo")}>Load DEMO v1.1</button>
          <button className="btn secondary" onClick={() => loadTemplate("production")}>New Production project</button>
        </div>
        <div className="field" style={{ marginTop: 16, maxWidth: 420 }}>
          <label>Import a V3 v1.1 workbook</label>
          <input type="file" accept=".xlsx" onChange={(event) => {
            const file = event.target.files?.[0];
            if (file) void importFile(file).then(() => setMessage(`Imported ${file.name}`));
          }} />
        </div>
      </section>
      <NeedWorkbook>
        <section className="card">
          <strong>Export complete workbook</strong>
          <p className="muted">The exported file keeps every worksheet, formula, table and scenario. Open it in Excel to recalculate. Cached formula results are not treated as current application results.</p>
          <p>Current source: {workspace?.sourceFilename}. Dirty: {workspace?.dirty ? "yes" : "no"}.</p>
          <button className="btn" onClick={() => exportWorkbook().then(() => setMessage("Exported full workbook")).catch((err) => setMessage(err.message))}>
            Export to Excel
          </button>
        </section>
      </NeedWorkbook>
    </>
  );
}
