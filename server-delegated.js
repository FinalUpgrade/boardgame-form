import 'dotenv/config';
import express from "express";
import path from "path";
import { fileURLToPath } from "url";
import crypto from "crypto";
import { appendRatingRowDelegated, exchangeCodeForTokens } from "./graph-delegated.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, "public")));

const PORT = process.env.PORT || 3000;
const BASE_URL = process.env.BASE_URL || `http://localhost:${PORT}`;
const AUTH_TENANT = process.env.AUTH_TENANT || "consumers";
const AUTH_HOST = `https://login.microsoftonline.com/${AUTH_TENANT}/oauth2/v2.0`;
const SCOPES = (process.env.OAUTH_SCOPES || "offline_access Files.ReadWrite").split(/\s+/);

const STATE = new Map();
app.get("/login", (req, res) => {
  const state = crypto.randomBytes(16).toString("base64url");
  STATE.set(state, Date.now());
  const url = new URL(`${AUTH_HOST}/authorize`);
  url.searchParams.set("client_id", process.env.AZURE_CLIENT_ID);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", process.env.REDIRECT_URI);
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", SCOPES.join(" "));
  url.searchParams.set("state", state);
  url.searchParams.set("prompt", "select_account");
  res.redirect(url.toString());
});

app.get("/callback", async (req, res) => {
  try {
    const { code, state } = req.query;
    if (!code || !state) return res.status(400).send("Missing code/state");
    const issued = STATE.get(state);
    STATE.delete(state);
    if (!issued || Date.now() - issued > 5 * 60 * 1000) return res.status(400).send("State expired");
    await exchangeCodeForTokens(code);
    res.send("<h2>Signed in!</h2><p>You can close this tab and use the app now.</p>");
  } catch (e) {
    res.status(500).send("OAuth error: " + (e.message || e));
  }
});

app.post("/api/submit", async (req, res) => {
  try {
    const {
      game, player,
      enjoyment, themeIntegration, replayability, rulesClarity, artDirection, componentsQuality, pacing,
      keeper
    } = req.body;

    if (!game || !player) return res.status(400).json({ error: "game and player are required" });
    const allowed = ["Mando","Martin","Justin","Aaron"];
    if (!allowed.includes(player)) return res.status(400).json({ error: "invalid player" });

    function ok(v) {
      const n = Number(v);
      return isFinite(n) && n >= 1 && n <= 5 && Math.abs(n * 2 - Math.round(n * 2)) < 1e-9;
    }
    const nums = { enjoyment, themeIntegration, replayability, rulesClarity, artDirection, componentsQuality, pacing };
    for (const [k, v] of Object.entries(nums)) {
      if (!ok(v)) return res.status(400).json({ error: `Invalid ${k} (use 1.0–5.0 in 0.5 steps)` });
    }
    const k = (keeper || "").toString().toLowerCase();
    const keeperText = k === "yes" ? "Yes" : k === "no" ? "No" : null;
    if (!keeperText) return res.status(400).json({ error: "keeper must be Yes or No" });

    await appendRatingRowDelegated({
      game: game.trim(),
      player,
      enjoyment: Number(enjoyment),
      themeIntegration: Number(themeIntegration),
      replayability: Number(replayability),
      rulesClarity: Number(rulesClarity),
      artDirection: Number(artDirection),
      componentsQuality: Number(componentsQuality),
      pacing: Number(pacing),
      keeper: keeperText
    });

    res.json({ ok: true, message: `Recorded ${player} for ${game.trim()}` });
  } catch (e) {
    console.error(e);
    res.status(500).json({ error: e.message || "Server error" });
  }
});

app.listen(PORT, () => console.log(`Listening on ${BASE_URL}`));
