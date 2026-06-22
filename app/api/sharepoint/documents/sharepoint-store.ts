export type NvidiaDocumentVisibility = "context_only" | "library_plus_context";
export type NvidiaDocumentSourceType =
  | "user_upload"
  | "jensen_output"
  | "advisor_output";

export type NvidiaDocumentRecord = {
  id: string;
  title: string;
  fileName: string;
  sharePointItemId: string;
  sharePointDriveId: string;
  sharePointUrl: string;
  libraryPath: string;
  uploadedBy: string;
  uploadedAt: string;
  sourceType: NvidiaDocumentSourceType;
  visibility: NvidiaDocumentVisibility;
  mimeType: string;
  sizeBytes: number;
  status: "available";
  tags?: string[];
  contextText?: string;
};

type GraphDriveItem = {
  id: string;
  name: string;
  webUrl?: string;
  size?: number;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  file?: { mimeType?: string };
  folder?: unknown;
};

const graphBaseUrl = "https://graph.microsoft.com/v1.0";
const metadataFolderPath = ".dccc-nvidia-document-metadata";
const documentFolderPath = "nvidia-strategy";

export class SharePointRouteError extends Error {
  status: number;

  constructor(message: string, status: number) {
    super(message);
    this.status = status;
  }
}

function requiredEnv(name: string) {
  const value = process.env[name]?.trim();
  if (!value) throw new Error(`${name} is not configured.`);
  return value;
}

function getOptionalEnv(name: string) {
  return process.env[name]?.trim() ?? "";
}

function normalizeVisibility(value: FormDataEntryValue | string | null): NvidiaDocumentVisibility {
  return value === "context_only" || value === "context-only"
    ? "context_only"
    : "library_plus_context";
}

function normalizeSourceType(value: FormDataEntryValue | string | null): NvidiaDocumentSourceType {
  if (value === "jensen_output") return "jensen_output";
  if (value === "advisor_output" || value === "advisor-output") return "advisor_output";
  return "user_upload";
}

function normalizeTags(value: FormDataEntryValue | null) {
  if (typeof value !== "string") return [];
  return value
    .split(",")
    .map((tag) => tag.trim())
    .filter(Boolean)
    .slice(0, 12);
}

function sanitizePathSegment(value: string) {
  return value
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 140);
}

function metadataPath(id: string) {
  return `${metadataFolderPath}/${sanitizePathSegment(id)}.json`;
}

function encodeGraphPath(path: string) {
  return path.split("/").map(encodeURIComponent).join("/");
}

async function getAccessToken() {
  const tenantId = requiredEnv("SHAREPOINT_TENANT_ID");
  const clientId = requiredEnv("SHAREPOINT_CLIENT_ID");
  const clientSecret = requiredEnv("SHAREPOINT_CLIENT_SECRET");
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });

  const response = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    { method: "POST", body },
  );
  const data = (await response.json()) as { access_token?: string; error_description?: string };

  if (!response.ok || !data.access_token) {
    throw new Error(data.error_description || "SharePoint authentication failed.");
  }

  return data.access_token;
}

async function graphFetch<T>(
  token: string,
  path: string,
  init: RequestInit = {},
): Promise<T> {
  const response = await fetch(`${graphBaseUrl}${path}`, {
    ...init,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(init.headers ?? {}),
    },
  });
  const text = await response.text();
  const data = text ? (JSON.parse(text) as T & { error?: { message?: string } }) : ({} as T);

  if (!response.ok) {
    throw new Error(data.error?.message || `SharePoint request failed with ${response.status}.`);
  }

  return data as T;
}

async function getSharePointLocation(token: string) {
  const siteUrl = new URL(requiredEnv("SHAREPOINT_SITE_URL"));
  const libraryName = requiredEnv("SHAREPOINT_LIBRARY_NAME");
  const sitePath = siteUrl.pathname.replace(/^\/|\/$/g, "");
  const site = await graphFetch<{ id: string }>(
    token,
    sitePath
      ? `/sites/${siteUrl.hostname}:/${sitePath}`
      : `/sites/${siteUrl.hostname}`,
  );
  const drives = await graphFetch<{ value?: { id: string; name: string }[] }>(
    token,
    `/sites/${site.id}/drives`,
  );
  const drive = drives.value?.find((candidate) => candidate.name === libraryName);

  if (!drive) {
    throw new Error(`SharePoint library "${libraryName}" was not found.`);
  }

  return { siteId: site.id, driveId: drive.id };
}

async function ensureMetadataFolder(token: string, driveId: string) {
  await ensureFolder(token, driveId, metadataFolderPath);
}

async function ensureDocumentFolder(token: string, driveId: string) {
  await ensureFolder(token, driveId, documentFolderPath);
}

async function ensureFolder(token: string, driveId: string, path: string) {
  try {
    await graphFetch(token, `/drives/${driveId}/root:/${encodeGraphPath(path)}`);
  } catch {
    await graphFetch(token, `/drives/${driveId}/root/children`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        name: path,
        folder: {},
        "@microsoft.graph.conflictBehavior": "replace",
      }),
    });
  }
}

async function uploadJson(token: string, driveId: string, path: string, value: unknown) {
  await graphFetch(token, `/drives/${driveId}/root:/${encodeGraphPath(path)}:/content`, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(value, null, 2),
  });
}

async function downloadJson<T>(token: string, driveId: string, path: string): Promise<T> {
  return graphFetch<T>(token, `/drives/${driveId}/root:/${encodeGraphPath(path)}:/content`);
}

export function sharePointConfigError(error: unknown) {
  const message = error instanceof Error ? error.message : "SharePoint is not configured.";
  if (error instanceof SharePointRouteError) {
    return Response.json({ error: message }, { status: error.status });
  }
  return Response.json({ error: message }, { status: message.includes("configured") ? 503 : 502 });
}

export async function listDocuments(request: Request) {
  try {
    const token = await getAccessToken();
    const { driveId } = await getSharePointLocation(token);
    await ensureMetadataFolder(token, driveId);
    const files = await graphFetch<{ value?: GraphDriveItem[] }>(
      token,
      `/drives/${driveId}/root:/${encodeGraphPath(metadataFolderPath)}:/children`,
    );
    const records = await Promise.all(
      (files.value ?? [])
        .filter((item) => !item.folder && item.name.endsWith(".json"))
        .map((item) =>
          downloadJson<NvidiaDocumentRecord>(token, driveId, `${metadataFolderPath}/${item.name}`),
        ),
    );
    const url = new URL(request.url);
    const visibility = url.searchParams.get("visibility");
    const sourceType = url.searchParams.get("sourceType");
    const search = url.searchParams.get("search")?.trim().toLowerCase() ?? "";

    return records
      .filter((record) => !visibility || record.visibility === normalizeVisibility(visibility))
      .filter((record) => !sourceType || record.sourceType === normalizeSourceType(sourceType))
      .filter((record) => {
        if (!search) return true;
        return [
          record.title,
          record.fileName,
          record.contextText ?? "",
          record.sharePointUrl,
          ...(record.tags ?? []),
        ]
          .join(" ")
          .toLowerCase()
          .includes(search);
      })
      .sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
  } catch (error) {
    throw error;
  }
}

export async function uploadDocument(request: Request) {
  const formData = await request.formData();
  const file = formData.get("file");
  if (!(file instanceof File)) {
    throw new SharePointRouteError("File is required.", 400);
  }

  const token = await getAccessToken();
  const { driveId } = await getSharePointLocation(token);
  await ensureMetadataFolder(token, driveId);
  await ensureDocumentFolder(token, driveId);

  const now = new Date().toISOString();
  const safeFileName = sanitizePathSegment(file.name) || `nvidia-document-${Date.now()}`;
  const uploadPath = `${documentFolderPath}/${Date.now()}-${safeFileName}`;
  const uploaded = await graphFetch<GraphDriveItem>(
    token,
    `/drives/${driveId}/root:/${encodeGraphPath(uploadPath)}:/content`,
    {
      method: "PUT",
      headers: { "Content-Type": file.type || "application/octet-stream" },
      body: file,
    },
  );
  const title =
    typeof formData.get("title") === "string" && String(formData.get("title")).trim()
      ? String(formData.get("title")).trim().slice(0, 180)
      : safeFileName.replace(/\.[^.]+$/, "").replaceAll("_", " ");
  const record: NvidiaDocumentRecord = {
    id: uploaded.id,
    title,
    fileName: safeFileName,
    sharePointItemId: uploaded.id,
    sharePointDriveId: driveId,
    sharePointUrl: uploaded.webUrl ?? "",
    libraryPath: uploadPath,
    uploadedBy: getOptionalEnv("SHAREPOINT_UPLOADED_BY") || "Data Center Command Center",
    uploadedAt: uploaded.createdDateTime ?? now,
    sourceType: normalizeSourceType(formData.get("sourceType")),
    visibility: normalizeVisibility(formData.get("visibility") ?? formData.get("scope")),
    mimeType: file.type || uploaded.file?.mimeType || "application/octet-stream",
    sizeBytes: uploaded.size ?? file.size,
    status: "available",
    tags: normalizeTags(formData.get("tags")),
    contextText:
      typeof formData.get("contextText") === "string"
        ? String(formData.get("contextText")).trim().slice(0, 5000)
        : "",
  };

  await uploadJson(token, driveId, metadataPath(record.id), record);
  return record;
}

export async function getDocument(id: string) {
  const token = await getAccessToken();
  const { driveId } = await getSharePointLocation(token);
  return downloadJson<NvidiaDocumentRecord>(token, driveId, metadataPath(id));
}

export async function updateDocumentVisibility(id: string, visibility: NvidiaDocumentVisibility) {
  const token = await getAccessToken();
  const { driveId } = await getSharePointLocation(token);
  const record = await downloadJson<NvidiaDocumentRecord>(token, driveId, metadataPath(id));
  const nextRecord = { ...record, visibility };
  await uploadJson(token, driveId, metadataPath(id), nextRecord);
  return nextRecord;
}

export async function getDocumentContentRedirect(id: string) {
  const record = await getDocument(id);
  if (!record.sharePointUrl) {
    return Response.json({ error: "SharePoint URL is unavailable." }, { status: 404 });
  }
  return Response.redirect(record.sharePointUrl, 302);
}
