import { readFile } from "node:fs/promises";
import { basename } from "node:path";

const sourcePath =
  process.argv[2] ||
  "/Users/willodonnell/Desktop/Simulation Engine/Infrastructure_for_the_Intelligent_Economy_v5.docx";
const graphBaseUrl = "https://graph.microsoft.com/v1.0";
const metadataFolderPath = ".dccc-nvidia-document-metadata";
const documentFolderPath = "nvidia-strategy";

async function loadLocalEnv() {
  try {
    const text = await readFile(".env.local", "utf8");
    for (const line of text.split(/\r?\n/)) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith("#")) continue;
      const equalsIndex = trimmed.indexOf("=");
      if (equalsIndex < 1) continue;
      const key = trimmed.slice(0, equalsIndex).trim();
      const rawValue = trimmed.slice(equalsIndex + 1).trim();
      if (process.env[key]) continue;
      process.env[key] = rawValue.replace(/^['"]|['"]$/g, "");
    }
  } catch {
    // The script can still run with exported environment variables.
  }
}

function requiredEnv(name) {
  const value = process.env[name]?.trim();
  if (!value) {
    throw new Error(`${name} is not configured.`);
  }
  return value;
}

function sanitizePathSegment(value) {
  return value
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 140);
}

function encodeGraphPath(path) {
  return path.split("/").map(encodeURIComponent).join("/");
}

async function getAccessToken() {
  const body = new URLSearchParams({
    client_id: requiredEnv("SHAREPOINT_CLIENT_ID"),
    client_secret: requiredEnv("SHAREPOINT_CLIENT_SECRET"),
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const response = await fetch(
    `https://login.microsoftonline.com/${requiredEnv("SHAREPOINT_TENANT_ID")}/oauth2/v2.0/token`,
    { method: "POST", body },
  );
  const data = await response.json();

  if (!response.ok || !data.access_token) {
    throw new Error(data.error_description || "SharePoint authentication failed.");
  }

  return data.access_token;
}

async function graphFetch(token, path, init = {}) {
  const response = await fetch(`${graphBaseUrl}${path}`, {
    ...init,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(init.headers || {}),
    },
  });
  const text = await response.text();
  const data = text ? JSON.parse(text) : {};

  if (!response.ok) {
    throw new Error(data.error?.message || `SharePoint request failed with ${response.status}.`);
  }

  return data;
}

async function getDriveId(token) {
  const siteUrl = new URL(requiredEnv("SHAREPOINT_SITE_URL"));
  const libraryName = requiredEnv("SHAREPOINT_LIBRARY_NAME");
  const sitePath = siteUrl.pathname.replace(/^\/|\/$/g, "");
  const site = await graphFetch(
    token,
    sitePath
      ? `/sites/${siteUrl.hostname}:/${sitePath}`
      : `/sites/${siteUrl.hostname}`,
  );
  const drives = await graphFetch(token, `/sites/${site.id}/drives`);
  const drive = drives.value?.find((candidate) => candidate.name === libraryName);

  if (!drive) {
    throw new Error(`SharePoint library "${libraryName}" was not found.`);
  }

  return drive.id;
}

async function ensureFolder(token, driveId, path) {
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

async function main() {
  await loadLocalEnv();
  const token = await getAccessToken();
  const driveId = await getDriveId(token);
  await ensureFolder(token, driveId, metadataFolderPath);
  await ensureFolder(token, driveId, documentFolderPath);

  const fileName = sanitizePathSegment(basename(sourcePath));
  const bytes = await readFile(sourcePath);
  const uploadPath = `${documentFolderPath}/${Date.now()}-${fileName}`;
  const uploaded = await graphFetch(
    token,
    `/drives/${driveId}/root:/${encodeGraphPath(uploadPath)}:/content`,
    {
      method: "PUT",
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      },
      body: new Blob([bytes]),
    },
  );
  const now = new Date().toISOString();
  const record = {
    id: uploaded.id,
    title: "Infrastructure for the Intelligent Economy v5",
    fileName,
    sharePointItemId: uploaded.id,
    sharePointDriveId: driveId,
    sharePointUrl: uploaded.webUrl || "",
    libraryPath: uploadPath,
    uploadedBy: process.env.SHAREPOINT_UPLOADED_BY?.trim() || "Data Center Command Center",
    uploadedAt: uploaded.createdDateTime || now,
    sourceType: "user_upload",
    visibility: "library_plus_context",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    sizeBytes: uploaded.size || bytes.byteLength,
    status: "available",
    tags: ["seed", "NVIDIA Strategy", "AI Factory"],
    contextText:
      "Reference document for the NVIDIA AI factory thesis and the broader infrastructure-for-intelligence vision.",
  };
  const metadataPath = `${metadataFolderPath}/${sanitizePathSegment(record.id)}.json`;
  await graphFetch(token, `/drives/${driveId}/root:/${encodeGraphPath(metadataPath)}:/content`, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(record, null, 2),
  });

  console.log(JSON.stringify(record, null, 2));
}

main().catch((error) => {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
});
