import { sql } from "./db";
import { exportWorkbook, importWorkbook, loadTemplate } from "./excel/workbook";
import type { ImportedSnapshot, ModelState, WorkspaceView } from "./types";

type WorkspaceRow = {
  id: string;
  name: string;
  source_kind: ModelState["sourceKind"];
  source_filename: string;
  dirty: boolean;
  snapshot_stale: boolean;
  model_json: ModelState;
  snapshot_json: ImportedSnapshot | null;
  updated_at: string | Date;
};

function asView(row: WorkspaceRow): WorkspaceView {
  return {
    id: row.id,
    name: row.name,
    sourceKind: row.source_kind,
    sourceFilename: row.source_filename,
    dirty: row.dirty,
    snapshotStale: row.snapshot_stale,
    updatedAt: new Date(row.updated_at).toISOString(),
    model: row.model_json,
    snapshot: row.snapshot_json,
  };
}

export async function getWorkspace(viewerSub: string): Promise<WorkspaceView | null> {
  const rows = await sql<WorkspaceRow>(
    `select id, name, source_kind, source_filename, dirty, snapshot_stale, model_json, snapshot_json, updated_at
     from workspaces where viewer_sub = $1`,
    [viewerSub],
  );
  return rows[0] ? asView(rows[0]) : null;
}

async function upsertWorkspace(args: {
  viewerSub: string;
  name: string;
  sourceKind: ModelState["sourceKind"];
  sourceFilename: string;
  model: ModelState;
  snapshot: ImportedSnapshot | null;
  baseline: Uint8Array;
  dirty: boolean;
  snapshotStale: boolean;
}): Promise<WorkspaceView> {
  const id = `ws-${args.viewerSub}`;
  await sql(
    `insert into workspaces (
        id, viewer_sub, name, source_kind, source_filename, model_version, dirty, snapshot_stale,
        model_json, snapshot_json, baseline_xlsx, updated_at
      ) values ($1,$2,$3,$4,$5,$6,$7,$8,$9::jsonb,$10::jsonb,$11, now())
      on conflict (viewer_sub) do update set
        name = excluded.name,
        source_kind = excluded.source_kind,
        source_filename = excluded.source_filename,
        model_version = excluded.model_version,
        dirty = excluded.dirty,
        snapshot_stale = excluded.snapshot_stale,
        model_json = excluded.model_json,
        snapshot_json = excluded.snapshot_json,
        baseline_xlsx = excluded.baseline_xlsx,
        updated_at = now()`,
    [
      id,
      args.viewerSub,
      args.name,
      args.sourceKind,
      args.sourceFilename,
      "V3 v1.1",
      args.dirty,
      args.snapshotStale,
      JSON.stringify(args.model),
      args.snapshot ? JSON.stringify(args.snapshot) : null,
      args.baseline,
    ],
  );
  const view = await getWorkspace(args.viewerSub);
  if (!view) throw new Error("Workspace was not saved");
  return view;
}

export async function importIntoWorkspace(
  viewerSub: string,
  bytes: Buffer,
  filename: string,
): Promise<WorkspaceView> {
  const imported = await importWorkbook(bytes, filename);
  return upsertWorkspace({
    viewerSub,
    name: imported.model.sourceKind.includes("demo") ? "DEMO workbook" : "Imported workbook",
    sourceKind: imported.model.sourceKind,
    sourceFilename: filename,
    model: imported.model,
    snapshot: imported.snapshot,
    baseline: bytes,
    dirty: false,
    snapshotStale: false,
  });
}

export async function loadTemplateIntoWorkspace(
  viewerSub: string,
  kind: "demo" | "production",
): Promise<WorkspaceView> {
  const bytes = await loadTemplate(kind);
  const filename =
    kind === "demo"
      ? "Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx"
      : "Atelier_Mochi_Financial_Model_V3_Production_v1.1.xlsx";
  const imported = await importWorkbook(bytes, filename);
  imported.model.sourceKind = kind;
  return upsertWorkspace({
    viewerSub,
    name: kind === "demo" ? "DEMO workbook" : "Production project",
    sourceKind: kind,
    sourceFilename: filename,
    model: imported.model,
    snapshot: imported.snapshot,
    baseline: bytes,
    dirty: false,
    snapshotStale: false,
  });
}

export async function saveModel(viewerSub: string, model: ModelState): Promise<WorkspaceView> {
  const current = await sql<{ baseline_xlsx: Buffer; snapshot_json: ImportedSnapshot | null; source_kind: ModelState["sourceKind"]; source_filename: string; name: string }>(
    `select baseline_xlsx, snapshot_json, source_kind, source_filename, name from workspaces where viewer_sub = $1`,
    [viewerSub],
  );
  if (!current[0]) throw new Error("No workbook is loaded");
  return upsertWorkspace({
    viewerSub,
    name: current[0].name,
    sourceKind: current[0].source_kind,
    sourceFilename: current[0].source_filename,
    model,
    snapshot: current[0].snapshot_json,
    baseline: Buffer.from(current[0].baseline_xlsx),
    dirty: true,
    snapshotStale: true,
  });
}

export async function exportWorkspace(viewerSub: string): Promise<{ bytes: Uint8Array; filename: string }> {
  const rows = await sql<{
    baseline_xlsx: Buffer;
    model_json: ModelState;
    source_kind: ModelState["sourceKind"];
  }>(`select baseline_xlsx, model_json, source_kind from workspaces where viewer_sub = $1`, [viewerSub]);
  if (!rows[0]) throw new Error("No workbook is loaded");
  let baseline: Uint8Array = Buffer.from(rows[0].baseline_xlsx);
  if (rows[0].source_kind === "production") {
    baseline = await loadTemplate("production");
  }
  const bytes = new Uint8Array(await exportWorkbook(baseline, rows[0].model_json));
  const filename =
    rows[0].source_kind === "demo" || rows[0].source_kind === "imported-demo"
      ? "Atelier_Mochi_Financial_Model_V3_DEMO_export.xlsx"
      : "Atelier_Mochi_Financial_Model_V3_Production_export.xlsx";
  return { bytes, filename };
}
