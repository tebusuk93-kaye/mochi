import { buildEngineView } from "@/lib/engine";
import { importIntoWorkspace } from "@/lib/workspace";
import { jsonError, viewerSub } from "@/lib/viewer";

export const dynamic = "force-dynamic";

export async function POST(request: Request) {
  try {
    const sub = await viewerSub(request);
    const form = await request.formData();
    const file = form.get("file");
    if (!(file instanceof File)) {
      return Response.json({ error: "Choose a V3 v1.1 .xlsx file" }, { status: 400 });
    }
    const bytes = Buffer.from(await file.arrayBuffer());
    const workspace = await importIntoWorkspace(sub, bytes, file.name);
    return Response.json(
      { workspace, engine: buildEngineView(workspace.model, workspace.snapshot, workspace.snapshotStale) },
      { headers: { "cache-control": "private, no-store" } },
    );
  } catch (error) {
    return jsonError(error);
  }
}
