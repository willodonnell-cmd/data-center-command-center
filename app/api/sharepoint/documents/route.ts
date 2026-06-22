import {
  listDocuments,
  sharePointConfigError,
  uploadDocument,
} from "./sharepoint-store";

export async function GET(request: Request) {
  try {
    return Response.json({ documents: await listDocuments(request) });
  } catch (error) {
    return sharePointConfigError(error);
  }
}

export async function POST(request: Request) {
  try {
    return Response.json({ document: await uploadDocument(request) });
  } catch (error) {
    return sharePointConfigError(error);
  }
}
