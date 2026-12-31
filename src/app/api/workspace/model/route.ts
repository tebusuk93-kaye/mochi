import { buildEngineView } from "@/lib/engine";
import type { ModelState } from "@/lib/types";
import { saveModel } from "@/lib/workspace";
import { jsonError, viewerSub } from "@/lib/viewer";

export const dynamic = "force-dynamic";

export async function PUT(request: Request) {
  try {
    const sub = await viewerSub(request);
    const body = (await request.json()) as { model?: ModelState };
    if (!body.model?.tables) {
      return Response.json({ error: "model is required" }, { status: 400 });
    }
    const workspace = await saveModel(sub, body.model);
    return Response.json(
      { workspace, engine: buildEngineView(workspace.model, workspace.snapshot, workspace.snapshotStale) },
      { headers: { "cache-control": "private, no-store" } },
    );
  } catch (error) {
    return jsonError(error);
  }
}
