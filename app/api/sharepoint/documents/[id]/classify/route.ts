import {
  sharePointConfigError,
  updateDocumentVisibility,
} from "../../sharepoint-store";

function normalizeVisibility(value: unknown) {
  return value === "context_only" || value === "context-only"
    ? "context_only"
    : "library_plus_context";
}

export async function POST(
  request: Request,
  { params }: { params: Promise<{ id: string }> },
) {
  try {
    const { id } = await params;
    const body = (await request.json()) as { visibility?: unknown };
    return Response.json({
      document: await updateDocumentVisibility(id, normalizeVisibility(body.visibility)),
    });
  } catch (error) {
    return sharePointConfigError(error);
  }
}
