import { env } from "cloudflare:workers";

type SharedStateRow = {
  value: string;
};

type SharedStateRequestBody = {
  key?: unknown;
  value?: unknown;
};

const allowedStateKeys = new Set([
  "data-center-command-center-enrichment-v1",
  "data-center-command-center-notes-v1",
  "data-center-command-center-follow-up-v1",
  "data-center-command-center-collections-v1",
  "data-center-command-center-content-overrides-v1",
  "data-center-command-center-manual-issues-v1",
  "data-center-command-center-manual-sections-v1",
  "data-center-command-center-nvidia-section-notes-v1",
  "data-center-command-center-nvidia-editable-boxes-v1",
  "data-center-command-center-nvidia-hidden-context-items-v1",
  "data-center-command-center-nvidia-context-order-v1",
]);

function getD1() {
  if (!env.DB) {
    throw new Error("Shared persistence is not configured. Set the Sites D1 binding to DB.");
  }
  return env.DB;
}

async function ensureSharedStateTable(db: D1Database) {
  await db
    .prepare(
      `CREATE TABLE IF NOT EXISTS shared_state (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL,
        updated_at TEXT NOT NULL
      )`,
    )
    .run();
}

function parseStateKey(value: unknown) {
  if (typeof value !== "string" || !allowedStateKeys.has(value)) {
    throw new Error("Unsupported shared state key.");
  }
  return value;
}

export async function GET(request: Request) {
  try {
    const key = parseStateKey(new URL(request.url).searchParams.get("key"));
    const db = getD1();
    await ensureSharedStateTable(db);

    const row = await db
      .prepare("SELECT value FROM shared_state WHERE key = ?")
      .bind(key)
      .first<SharedStateRow>();

    return Response.json({
      key,
      value: row ? JSON.parse(row.value) : null,
    });
  } catch (error) {
    return Response.json(
      { error: error instanceof Error ? error.message : "Could not load shared state." },
      { status: 503 },
    );
  }
}

export async function PUT(request: Request) {
  try {
    const body = (await request.json()) as SharedStateRequestBody;
    const key = parseStateKey(body.key);
    const db = getD1();
    await ensureSharedStateTable(db);

    await db
      .prepare(
        `INSERT INTO shared_state (key, value, updated_at)
         VALUES (?, ?, ?)
         ON CONFLICT(key) DO UPDATE SET
           value = excluded.value,
           updated_at = excluded.updated_at`,
      )
      .bind(key, JSON.stringify(body.value ?? null), new Date().toISOString())
      .run();

    return Response.json({ ok: true });
  } catch (error) {
    return Response.json(
      { error: error instanceof Error ? error.message : "Could not save shared state." },
      { status: 503 },
    );
  }
}
