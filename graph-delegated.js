import fs from "fs";
import path from "path";
import fetch from "node-fetch";

const TOKEN_FILE = path.join(process.cwd(), "refresh_token.json");
const AUTH_TENANT = process.env.AUTH_TENANT || "consumers"; // personal accounts
const AUTH_HOST = `https://login.microsoftonline.com/${AUTH_TENANT}/oauth2/v2.0`;
const GRAPH = "https://graph.microsoft.com/v1.0";

function getStoredRefreshToken() {
  if (process.env.GRAPH_REFRESH_TOKEN) return process.env.GRAPH_REFRESH_TOKEN.trim();
  try {
    const j = JSON.parse(fs.readFileSync(TOKEN_FILE, "utf8"));
    return j.refresh_token;
  } catch { return null; }
}

function saveRefreshToken(rt) {
  try { fs.writeFileSync(TOKEN_FILE, JSON.stringify({ refresh_token: rt }, null, 2)); } catch {}
}

export async function exchangeCodeForTokens(code) {
  const body = new URLSearchParams({
    client_id: process.env.AZURE_CLIENT_ID,
    client_secret: process.env.AZURE_CLIENT_SECRET,
    grant_type: "authorization_code",
    code,
    redirect_uri: process.env.REDIRECT_URI
  });
  const res = await fetch(`${AUTH_HOST}/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body
  });
  const json = await res.json();
  if (!res.ok) throw new Error(`token exchange failed: ${res.status} ${JSON.stringify(json)}`);
  if (json.refresh_token) saveRefreshToken(json.refresh_token);
  return json;
}

export async function getAccessTokenFromRefresh() {
  const rt = getStoredRefreshToken();
  if (!rt) throw new Error("No refresh token stored. Visit /login and complete sign-in once.");
  const body = new URLSearchParams({
    client_id: process.env.AZURE_CLIENT_ID,
    client_secret: process.env.AZURE_CLIENT_SECRET,
    grant_type: "refresh_token",
    refresh_token: rt,
    redirect_uri: process.env.REDIRECT_URI
  });
  const res = await fetch(`${AUTH_HOST}/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body
  });
  const json = await res.json();
  if (!res.ok) throw new Error(`refresh failed: ${res.status} ${JSON.stringify(json)}`);
  if (json.refresh_token && json.refresh_token !== rt) saveRefreshToken(json.refresh_token);
  return json.access_token;
}

function workbookPrefixByPath() {
  const pathPart = encodeURIComponent(process.env.GRAPH_FILE_PATH);
  return `/me/drive/root:/${pathPart}:/workbook`;
}

async function createSession(token) {
  const res = await fetch(`${GRAPH}${workbookPrefixByPath()}/createSession`, {
    method: "POST",
    headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({ persistChanges: true })
  });
  if (!res.ok) throw new Error(`createSession: ${res.status} ${await res.text()}`);
  const j = await res.json();
  return j.id;
}

async function listTables(token, session) {
  const res = await fetch(`${GRAPH}${workbookPrefixByPath()}/tables?$select=name,id`, {
    headers: { "Authorization": `Bearer ${token}`, "workbook-session-id": session }
  });
  if (!res.ok) throw new Error(`tables: ${res.status} ${await res.text()}`);
  const j = await res.json();
  return j.value || [];
}

async function getAllRows(token, session, tableId) {
  const res = await fetch(`${GRAPH}${workbookPrefixByPath()}/tables/${tableId}/rows?$select=index,values`, {
    headers: { "Authorization": `Bearer ${token}`, "workbook-session-id": session }
  });
  if (!res.ok) throw new Error(`rows: ${res.status} ${await res.text()}`);
  const j = await res.json();
  return j.value || [];
}

async function addRow(token, session, tableId, values) {
  const res = await fetch(`${GRAPH}${workbookPrefixByPath()}/tables/${tableId}/rows/add`, {
    method: "POST",
    headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "workbook-session-id": session },
    body: JSON.stringify({ values: [values] })
  });
  if (!res.ok) throw new Error(`add row: ${res.status} ${await res.text()}`);
  return res.json();
}

export async function appendRatingRowDelegated(payload) {
  const {
    game, player, enjoyment, themeIntegration, replayability,
    rulesClarity, artDirection, componentsQuality, pacing, keeper
  } = payload;

  const token = await getAccessTokenFromRefresh();
  const session = await createSession(token);

  const tables = await listTables(token, session);
  const tableName = process.env.WORKBOOK_TABLE_NAME || "tblRatings";
  const t = tables.find(x => x.name === tableName);
  if (!t) throw new Error(`Table not found: ${tableName}`);

  const rows = await getAllRows(token, session, t.id);
  const sameGame = rows
    .map(r => Array.isArray(r.values) ? r.values[0] : null)
    .filter(v => Array.isArray(v) && v.length >= 12 && String(v[0] ?? "").trim().toLowerCase() === game.toLowerCase());

  let earliest = null;
  for (const v of sameGame) {
    const ts = v[11];
    const d = ts ? new Date(ts) : null;
    if (d && !isNaN(d)) {
      if (!earliest || d < earliest) earliest = d;
    }
  }
  const datePlayed = earliest ? earliest.toISOString() : new Date().toISOString();

  const rowValues = [
    game,
    player,
    enjoyment,
    themeIntegration,
    replayability,
    rulesClarity,
    artDirection,
    componentsQuality,
    pacing,
    null,      // Player Average (table formula)
    keeper,
    datePlayed
  ];

  await addRow(token, session, t.id, rowValues);
}
