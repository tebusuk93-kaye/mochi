import { buildEngineView } from "@/lib/engine";
import { loadTemplateIntoWorkspace } from "@/lib/workspace";
import { jsonError, viewerSub } from "@/lib/viewer";

export const dynamic = "force-dynamic";

export async function POST(request: Request) {
  try {
    const sub = await viewerSub(request);
    const body = (await request.json()) as { kind?: "demo" | "production" };
    if (body.kind !== "demo" && body.kind !== "production") {
      return Response.json({ error: "kind must be demo or production" }, { status: 400 });
    }
    const workspace = await loadTemplateIntoWorkspace(sub, body.kind);
    return Response.json(
      { workspace, engine: buildEngineView(workspace.model, workspace.snapshot, workspace.snapshotStale) },
      { headers: { "cache-control": "private, no-store" } },
    );
  } catch (error) {
    return jsonError(error);
  }
}
