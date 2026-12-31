import { buildEngineView } from "@/lib/engine";
import { getWorkspace } from "@/lib/workspace";
import { jsonError, viewerSub } from "@/lib/viewer";

export const dynamic = "force-dynamic";

export async function GET(request: Request) {
  try {
    const sub = await viewerSub(request);
    const workspace = await getWorkspace(sub);
    if (!workspace) {
      return Response.json({ workspace: null }, { headers: { "cache-control": "private, no-store" } });
    }
    return Response.json(
      {
        workspace,
        engine: buildEngineView(workspace.model, workspace.snapshot, workspace.snapshotStale),
      },
      { headers: { "cache-control": "private, no-store" } },
    );
  } catch (error) {
    return jsonError(error);
  }
}
