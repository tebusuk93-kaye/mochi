import { getIdentity } from "../../cursor/identity";

export async function viewerSub(request: Request): Promise<string> {
  const identity = await getIdentity(request);
  if (!identity.verified) {
    throw Object.assign(new Error("unauthorized"), { status: 401, reason: identity.reason });
  }
  return identity.sub;
}

export function jsonError(error: unknown): Response {
  const status = typeof error === "object" && error && "status" in error ? Number((error as { status: number }).status) : 400;
  const message = error instanceof Error ? error.message : "Request failed";
  return Response.json({ error: message }, { status: status || 400, headers: { "cache-control": "private, no-store" } });
}
