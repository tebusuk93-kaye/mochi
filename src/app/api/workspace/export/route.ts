import { exportWorkspace } from "@/lib/workspace";
import { jsonError, viewerSub } from "@/lib/viewer";

export const dynamic = "force-dynamic";

export async function GET(request: Request) {
  try {
    const sub = await viewerSub(request);
    const exported = await exportWorkspace(sub);
    return new Response(new Uint8Array(exported.bytes), {
      headers: {
        "content-type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "content-disposition": `attachment; filename="${exported.filename}"`,
        "cache-control": "private, no-store",
      },
    });
  } catch (error) {
    return jsonError(error);
  }
}
