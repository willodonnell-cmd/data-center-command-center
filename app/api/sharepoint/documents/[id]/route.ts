import { getDocument, sharePointConfigError } from "../sharepoint-store";

export async function GET(
  _request: Request,
  { params }: { params: Promise<{ id: string }> },
) {
  try {
    const { id } = await params;
    return Response.json({ document: await getDocument(id) });
  } catch (error) {
    return sharePointConfigError(error);
  }
}
