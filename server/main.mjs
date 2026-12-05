import { spawn } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { GoogleGenAI } from "@google/genai";
import {
  buildAuthStatus,
  clearOAuthSession,
  ensureValidAccessToken,
  openExternalUrl,
  runInteractiveOAuthLogin,
  saveClientJsonToVault,
} from "./oauth-bridge.mjs";
import { maskSecret, readVault, writeVault } from "./secret-store.mjs";
import {
  checkGithubUpdate,
  getUpdateProgress,
  performOneClickUpdate,
} from "./updater.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const SESSION_TOKEN = crypto.randomBytes(24).toString("hex");
const DIST_DIR = process.env.WORKBENCH_DIST_DIR
  ? path.resolve(process.env.WORKBENCH_DIST_DIR)
  : path.resolve(__dirname, "..", "dist");

function getUserDataDir() {
  return path.resolve(process.env.WORKBENCH_USER_DATA_DIR || process.cwd());
}

function getCacheDocsDir() {
  return path.join(getUserDataDir(), ".local-cache", "docs");
}

const DOC_CACHE_TTL_MS = 7 * 24 * 60 * 60 * 1000;

function sanitizeCacheFileId(rawId) {
  const s = String(rawId || "").trim();
  if (!/^[A-Za-z0-9_-]{8,120}$/.test(s)) return "";
  return s;
}

const MIME_MAP = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".json": "application/json; charset=utf-8",
};

function parseKeys(raw) {
  return String(raw || "")
    .split(/[\r\n,;]+/)
    .map((k) => k.trim())
    .filter((k) => k.length >= 16);
}

let geminiRoundRobinCursor = 0;

async function callSingleGeminiKey(apiKey, { model, systemInstruction, userPrompt, jsonSchema }) {
  const targetModel = String(model || "gemini-3.8-flash").trim() || "gemini-3.8-flash";
  const ai = new GoogleGenAI({ apiKey });
  const interaction = await ai.interactions.create({
    model: targetModel,
    ...(systemInstruction ? { system_instruction: String(systemInstruction) } : {}),
    input: String(userPrompt || ""),
    response_format: {
      type: "text",
      mime_type: "application/json",
      schema: jsonSchema,
    },
    generation_config: {
      max_output_tokens: 16384,
    },
    store: false,
  });

  const rawText = String(interaction.output_text || "").trim();
  if (!rawText) {
    throw new Error("Gemini 返回空内容");
  }
  return JSON.parse(rawText);
}

let quitForUpdateHandler = null;

async function dispatchApi(cmd, body) {
  if (cmd === "check_update") {
    return checkGithubUpdate({ force: Boolean(body.force) });
  }
  if (cmd === "get_update_progress") {
    return getUpdateProgress();
  }
  if (cmd === "perform_update") {
    return performOneClickUpdate({ onRequestQuit: quitForUpdateHandler });
  }
  if (cmd === "get_auth_status") {
    return buildAuthStatus(readVault());
  }
  if (cmd === "save_oauth_client_json") {
    return saveClientJsonToVault(String(body.rawJson || ""));
  }
  if (cmd === "start_oauth_login") {
    return runInteractiveOAuthLogin();
  }
  if (cmd === "logout_oauth") {
    return clearOAuthSession();
  }
  if (cmd === "get_valid_access_token") {
    return ensureValidAccessToken();
  }
  if (cmd === "get_gemini_key_summary") {
    const keys = readVault().geminiKeys || [];
    return { count: keys.length, maskedKeys: keys.map(maskSecret) };
  }
  if (cmd === "save_gemini_keys") {
    const incoming = parseKeys(body.rawKeysText);
    const vault = readVault();
    const existing = Array.isArray(vault.geminiKeys) ? vault.geminiKeys : [];
    const merged = body.append ? [...new Set([...existing, ...incoming])] : incoming;
    vault.geminiKeys = merged;
    writeVault(vault);
    return { count: merged.length, maskedKeys: merged.map(maskSecret) };
  }
  if (cmd === "delete_gemini_key") {
    const idx = Number(body.index);
    const vault = readVault();
    const existing = Array.isArray(vault.geminiKeys) ? [...vault.geminiKeys] : [];
    if (Number.isInteger(idx) && idx >= 0 && idx < existing.length) {
      existing.splice(idx, 1);
      vault.geminiKeys = existing;
      writeVault(vault);
    }
    return { count: existing.length, maskedKeys: existing.map(maskSecret) };
  }
  if (cmd === "get_plain_gemini_keys") {
    return readVault().geminiKeys || [];
  }
  if (cmd === "test_gemini_keys") {
    const keys = readVault().geminiKeys || [];
    const model = String(body.model || "gemini-3.8-flash").trim() || "gemini-3.8-flash";
    const reports = [];
    for (let i = 0; i < keys.length; i += 1) {
      const k = keys[i];
      const t0 = Date.now();
      try {
        await callSingleGeminiKey(k, {
          model,
          systemInstruction: 'Return JSON {"ok": true}.',
          userPrompt: "ping",
          jsonSchema: {
            type: "object",
            properties: { ok: { type: "boolean" } },
            required: ["ok"],
          },
        });
        reports.push({
          index: i,
          maskedKey: maskSecret(k),
          ok: true,
          latencyMs: Math.max(1, Date.now() - t0),
          detail: `可用 · ${model} (${Math.max(1, Date.now() - t0)}ms)`,
        });
      } catch (err) {
        reports.push({
          index: i,
          maskedKey: maskSecret(k),
          ok: false,
          latencyMs: Math.max(1, Date.now() - t0),
          detail: (err instanceof Error ? err.message : String(err)).slice(0, 140),
        });
      }
    }
    return reports;
  }
  if (cmd === "call_gemini_structured") {
    const keys = readVault().geminiKeys || [];
    if (keys.length === 0) {
      throw new Error("未配置 Gemini API Key，请在右上角「设置与云端库」中添加密钥");
    }
    const rotation = body.rotation === "failover" ? "failover" : "round_robin";
    const start = rotation === "round_robin" ? geminiRoundRobinCursor++ % keys.length : 0;
    let lastErr = null;
    for (let attempt = 0; attempt < keys.length; attempt += 1) {
      const key = keys[(start + attempt) % keys.length];
      try {
        return await callSingleGeminiKey(key, {
          model: body.model,
          systemInstruction: body.systemInstruction,
          userPrompt: body.userPrompt,
          jsonSchema: body.jsonSchema,
        });
      } catch (err) {
        lastErr = err;
      }
    }
    throw lastErr instanceof Error ? lastErr : new Error("所有 Gemini API Key 请求均失败");
  }
  if (cmd === "fetch_public_sheet_xlsx_base64") {
    const sid = String(body.spreadsheetId || "").trim();
    if (!/^[A-Za-z0-9_-]{15,80}$/.test(sid)) {
      throw new Error("无效的 Google 表格 ID");
    }
    const exportUrl = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sid)}/export?format=xlsx`;
    const resp = await fetch(exportUrl, { redirect: "follow" });
    if (!resp.ok) {
      throw new Error(`无法匿名导出该表格 (HTTP ${resp.status})，请在右上角「设置」登录 Google OAuth 授权账号`);
    }
    const ct = resp.headers.get("content-type") || "";
    if (ct.includes("text/html")) {
      throw new Error("该 Google 表格未开启公开链接查看权限，请在右上角「设置」登录已授权的 Google 账号");
    }
    const ab = await resp.arrayBuffer();
    if (ab.byteLength > 24 * 1024 * 1024) {
      throw new Error("Google 表格导出体积超过 24MB 上限");
    }
    return Buffer.from(ab).toString("base64");
  }
  if (cmd === "read_doc_cache") {
    const fid = sanitizeCacheFileId(body.fileId);
    if (!fid) return null;
    const fp = path.join(getCacheDocsDir(), `${fid}.json`);
    if (!fs.existsSync(fp)) return null;
    try {
      const parsed = JSON.parse(fs.readFileSync(fp, "utf8"));
      if (!parsed || typeof parsed.cachedAt !== "number" || Date.now() - parsed.cachedAt > DOC_CACHE_TTL_MS) {
        return null;
      }
      return Array.isArray(parsed.paragraphs) ? parsed.paragraphs : null;
    } catch {
      return null;
    }
  }
  if (cmd === "write_doc_cache") {
    const fid = sanitizeCacheFileId(body.fileId);
    if (!fid || !Array.isArray(body.paragraphs)) return { ok: false };
    const cacheDir = getCacheDocsDir();
    fs.mkdirSync(cacheDir, { recursive: true });
    const fp = path.join(cacheDir, `${fid}.json`);
    fs.writeFileSync(
      fp,
      JSON.stringify({ cachedAt: Date.now(), paragraphs: body.paragraphs }),
      "utf8",
    );
    return { ok: true };
  }
  if (cmd === "append_diag_log") {
    const logDir = path.join(getUserDataDir(), "logs");
    fs.mkdirSync(logDir, { recursive: true });
    const safeLine = String(body.line || "")
      .replace(/Bearer\s+[A-Za-z0-9._-]+/gi, "Bearer [REDACTED]")
      .replace(/\bya29\.[A-Za-z0-9._-]+/g, "[REDACTED_TOKEN]")
      .replace(/\bAIza[0-9A-Za-z_-]{20,}/g, "[REDACTED_API_KEY]")
      .slice(0, 2000);
    fs.appendFileSync(path.join(logDir, "workbench.log"), `${safeLine}\n`, "utf8");
    return { ok: true };
  }
  throw new Error(`未知接口命令: ${cmd}`);
}

function launchNativeLikeWindow(url) {
  if (process.argv.includes("--no-open")) return;
  if (process.platform === "win32") {
    const candidates = [
      "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
      "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
    ];
    for (const bin of candidates) {
      if (fs.existsSync(bin)) {
        spawn(bin, [`--app=${url}`, "--window-size=1360,860"], {
          detached: true,
          stdio: "ignore",
        }).unref();
        return;
      }
    }
  } else if (process.platform === "darwin") {
    const chrome = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome";
    if (fs.existsSync(chrome)) {
      spawn(chrome, [`--app=${url}`, "--window-size=1360,860"], {
        detached: true,
        stdio: "ignore",
      }).unref();
      return;
    }
  }
  openExternalUrl(url);
}

const MAX_API_BODY_BYTES = 2 * 1024 * 1024;

function isTokenEqual(a, b) {
  const ba = Buffer.from(String(a || ""), "utf8");
  const bb = Buffer.from(String(b || ""), "utf8");
  return ba.length === bb.length && crypto.timingSafeEqual(ba, bb);
}

function isAllowedLocalOrigin(originHeader) {
  if (!originHeader) return true;
  try {
    const u = new URL(originHeader);
    return u.protocol === "http:" && (u.hostname === "127.0.0.1" || u.hostname === "localhost");
  } catch {
    return false;
  }
}

function listenWithPreferredPorts(server, candidatePorts) {
  return new Promise((resolve, reject) => {
    let idx = 0;
    const tryNext = () => {
      const port = candidatePorts[idx];
      const onError = (err) => {
        server.removeListener("listening", onListening);
        if (err && err.code === "EADDRINUSE" && idx + 1 < candidatePorts.length) {
          idx += 1;
          tryNext();
        } else {
          reject(err);
        }
      };
      const onListening = () => {
        server.removeListener("error", onError);
        resolve(server.address());
      };
      server.once("error", onError);
      server.once("listening", onListening);
      server.listen(port, "127.0.0.1");
    };
    tryNext();
  });
}

export async function startWorkbenchServer(opts = {}) {
  if (typeof opts.onRequestQuit === "function") {
    quitForUpdateHandler = opts.onRequestQuit;
  }
  const isDev = Boolean(opts.isDev ?? process.argv.includes("--dev"));
  const openBrowser = Boolean(opts.openBrowser ?? !process.argv.includes("--no-open"));
  let vite = null;
  if (isDev) {
    const { createServer: createViteServer } = await import("vite");
    vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
  }

  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url || "/", "http://127.0.0.1");

    if (url.pathname.startsWith("/api/") && req.method === "POST") {
      if (!isAllowedLocalOrigin(req.headers.origin) || !isTokenEqual(req.headers["x-workbench-token"], SESSION_TOKEN)) {
        res.writeHead(403, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ ok: false, error: "本地会话令牌或来源校验不匹配，请刷新工作台页面" }));
        return;
      }

      const chunks = [];
      let totalBytes = 0;
      for await (const ch of req) {
        totalBytes += ch.length;
        if (totalBytes > MAX_API_BODY_BYTES) {
          res.writeHead(413, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: false, error: "请求体过大" }));
          return;
        }
        chunks.push(ch);
      }
      const rawBody = Buffer.concat(chunks).toString("utf8");
      try {
        const body = rawBody ? JSON.parse(rawBody) : {};
        const cmd = url.pathname.slice("/api/".length);
        const result = await dispatchApi(cmd, body);
        res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ ok: true, result }));
      } catch (err) {
        res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
        res.end(
          JSON.stringify({
            ok: false,
            error: err instanceof Error ? err.message : String(err),
          }),
        );
      }
      return;
    }

    if (vite) {
      vite.middlewares(req, res);
      return;
    }

    const relPath = url.pathname === "/" ? "index.html" : url.pathname.replace(/^\/+/, "");
    const safePath = path.resolve(DIST_DIR, relPath);
    const relFromDist = path.relative(DIST_DIR, safePath);
    const insideDist = !relFromDist.startsWith("..") && !path.isAbsolute(relFromDist);
    if (!insideDist || !fs.existsSync(safePath) || fs.statSync(safePath).isDirectory()) {
      const indexFile = path.join(DIST_DIR, "index.html");
      if (fs.existsSync(indexFile)) {
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
        res.end(fs.readFileSync(indexFile));
        return;
      }
      res.writeHead(404);
      res.end("Not found");
      return;
    }

    const ext = path.extname(safePath).toLowerCase();
    res.writeHead(200, { "Content-Type": MIME_MAP[ext] || "application/octet-stream" });
    res.end(fs.readFileSync(safePath));
  });

  const envPort = Number(process.env.PORT || 0);
  const candidatePorts = envPort > 0 ? [envPort] : [17860, 17861, 17862, 17863, 0];
  const addr = await listenWithPreferredPorts(server, candidatePorts);
  const launchUrl = `http://127.0.0.1:${addr.port}/?wb_token=${SESSION_TOKEN}`;
  console.log(`剧本整理工作台已启动: ${launchUrl}`);
  if (openBrowser) {
    launchNativeLikeWindow(launchUrl);
  }
  return { server, port: addr.port, url: launchUrl };
}

const isDirectEntry =
  process.argv[1] && path.resolve(process.argv[1]) === path.resolve(__filename);
if (isDirectEntry) {
  startWorkbenchServer();
}
