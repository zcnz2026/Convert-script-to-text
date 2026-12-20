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
let nativeDialogHooks = null;

function runPowerShellSta(scriptText) {
  return new Promise((resolve, reject) => {
    const encoded = Buffer.from(scriptText, "utf16le").toString("base64");
    const child = spawn(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-Sta", "-EncodedCommand", encoded],
      { windowsHide: true },
    );
    const outChunks = [];
    const errChunks = [];
    child.stdout.on("data", (d) => outChunks.push(d));
    child.stderr.on("data", (d) => errChunks.push(d));
    child.on("error", reject);
    child.on("close", (code) => {
      const stdout = Buffer.concat(outChunks).toString("utf8").trim();
      if (code !== 0 && !stdout) {
        const stderr = Buffer.concat(errChunks).toString("utf8").trim();
        reject(new Error(stderr || `系统文件选择框退出码 ${code}`));
        return;
      }
      resolve(stdout);
    });
  });
}

function runOsascript(scriptText) {
  return new Promise((resolve, reject) => {
    const child = spawn("osascript", ["-e", scriptText]);
    const outChunks = [];
    child.stdout.on("data", (d) => outChunks.push(d));
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) {
        resolve("");
        return;
      }
      resolve(Buffer.concat(outChunks).toString("utf8").trim());
    });
  });
}

async function fallbackPickDocxFiles({ title, defaultDir } = {}) {
  const safeTitle = String(title || "选择 Word 文档 (.docx)").replace(/'/g, "''");
  const safeDir = defaultDir && fs.existsSync(defaultDir) ? String(defaultDir).replace(/'/g, "''") : "";
  if (process.platform === "win32") {
    const ps = [
      "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8",
      "Add-Type -AssemblyName System.Windows.Forms",
      "$top = New-Object System.Windows.Forms.Form",
      "$top.TopMost = $true",
      "$dlg = New-Object System.Windows.Forms.OpenFileDialog",
      `$dlg.Title = '${safeTitle}'`,
      "$dlg.Filter = 'Word 文档 (*.docx)|*.docx'",
      "$dlg.Multiselect = $true",
      safeDir ? `$dlg.InitialDirectory = '${safeDir}'` : "",
      "if ($dlg.ShowDialog($top) -eq [System.Windows.Forms.DialogResult]::OK) {",
      "  $dlg.FileNames | ConvertTo-Json -Compress",
      "} else { '[]' }",
      "$top.Dispose()",
    ]
      .filter(Boolean)
      .join("\n");
    const out = await runPowerShellSta(ps);
    if (!out) return [];
    const parsed = JSON.parse(out);
    return Array.isArray(parsed) ? parsed : parsed ? [String(parsed)] : [];
  }
  if (process.platform === "darwin") {
    const osa = [
      `set chosen to choose file with prompt "${safeTitle.replace(/"/g, '\\"')}" of type {"org.openxmlformats.wordprocessingml.document", "docx"} with multiple selections allowed`,
      "set outList to {}",
      "repeat with f in chosen",
      "  set end of outList to POSIX path of f",
      "end repeat",
      "set AppleScript's text item delimiters to linefeed",
      "return outList as text",
    ].join("\n");
    const out = await runOsascript(osa);
    return out ? out.split(/\r?\n/).map((x) => x.trim()).filter(Boolean) : [];
  }
  return [];
}

async function fallbackPickFolder({ title, defaultDir } = {}) {
  const safeTitle = String(title || "选择文件夹").replace(/'/g, "''");
  const safeDir = defaultDir && fs.existsSync(defaultDir) ? String(defaultDir).replace(/'/g, "''") : "";
  if (process.platform === "win32") {
    const ps = [
      "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8",
      "Add-Type -AssemblyName System.Windows.Forms",
      "$top = New-Object System.Windows.Forms.Form",
      "$top.TopMost = $true",
      "$dlg = New-Object System.Windows.Forms.FolderBrowserDialog",
      `$dlg.Description = '${safeTitle}'`,
      "$dlg.ShowNewFolderButton = $true",
      safeDir ? `$dlg.SelectedPath = '${safeDir}'` : "",
      "if ($dlg.ShowDialog($top) -eq [System.Windows.Forms.DialogResult]::OK) {",
      "  Write-Output $dlg.SelectedPath",
      "}",
      "$top.Dispose()",
    ]
      .filter(Boolean)
      .join("\n");
    return await runPowerShellSta(ps);
  }
  if (process.platform === "darwin") {
    const osa = `POSIX path of (choose folder with prompt "${safeTitle.replace(/"/g, '\\"')}")`;
    return await runOsascript(osa);
  }
  return "";
}

function isMergedOutputFileName(fileName) {
  const base = path.basename(fileName);
  const stem = base.toLowerCase().endsWith(".docx") ? base.slice(0, -5) : base;
  if (stem.includes("外文单语稿")) return true;
  if (/[\s\-—–_]三语稿(?:[\s\-—–_]*20\d{6})?$/.test(stem)) {
    const hasPart =
      /(?:[Pp]art|[Pp]t\.?)\s*0*\d{1,3}|第\s*0*\d{1,3}\s*(?:部分|分篇)|-\s*0*\d{1,2}\s*[\-—–_]\s*三语稿/.test(
        stem,
      );
    return !hasPart;
  }
  return false;
}

function scanLocalDocxInputs(rawPaths, excludeMergedOutputs = false) {
  const files = [];
  const seen = new Set();
  let firstDir = "";

  const walkDir = (dirPath) => {
    let entries;
    try {
      entries = fs.readdirSync(dirPath, { withFileTypes: true });
    } catch {
      return;
    }
    entries.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    for (const ent of entries) {
      if (!ent.name || ent.name.startsWith("~$") || ent.name.startsWith(".")) continue;
      if (ent.name === "node_modules") continue;
      const full = path.join(dirPath, ent.name);
      if (ent.isDirectory()) {
        walkDir(full);
      } else if (ent.isFile() && ent.name.toLowerCase().endsWith(".docx")) {
        if (excludeMergedOutputs && isMergedOutputFileName(ent.name)) continue;
        const normKey = process.platform === "win32" ? full.toLowerCase() : full;
        if (seen.has(normKey)) continue;
        seen.add(normKey);
        const st = fs.statSync(full);
        files.push({
          filePath: full,
          fileName: ent.name,
          parentDir: path.dirname(full),
          sizeBytes: st.size,
          mtimeMs: st.mtimeMs,
        });
      }
    }
  };

  for (const item of Array.isArray(rawPaths) ? rawPaths : []) {
    const pStr = String(item || "").trim();
    if (!pStr) continue;
    const resolved = path.resolve(pStr);
    if (!fs.existsSync(resolved)) continue;
    const st = fs.statSync(resolved);
    if (st.isDirectory()) {
      if (!firstDir) firstDir = resolved;
      walkDir(resolved);
    } else if (
      st.isFile() &&
      resolved.toLowerCase().endsWith(".docx") &&
      !path.basename(resolved).startsWith("~$")
    ) {
      if (!firstDir) firstDir = path.dirname(resolved);
      const normKey = process.platform === "win32" ? resolved.toLowerCase() : resolved;
      if (seen.has(normKey)) continue;
      seen.add(normKey);
      files.push({
        filePath: resolved,
        fileName: path.basename(resolved),
        parentDir: path.dirname(resolved),
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
      });
    }
  }

  return { files, firstDir };
}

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
  if (cmd === "pick_local_docx_files") {
    if (nativeDialogHooks && typeof nativeDialogHooks.pickDocxFiles === "function") {
      return nativeDialogHooks.pickDocxFiles({
        title: body.title,
        defaultDir: body.defaultDir,
      });
    }
    return fallbackPickDocxFiles({ title: body.title, defaultDir: body.defaultDir });
  }
  if (cmd === "pick_local_folder") {
    if (nativeDialogHooks && typeof nativeDialogHooks.pickFolder === "function") {
      return nativeDialogHooks.pickFolder({
        title: body.title,
        defaultDir: body.defaultDir,
      });
    }
    return fallbackPickFolder({ title: body.title, defaultDir: body.defaultDir });
  }
  if (cmd === "scan_local_docx_paths") {
    return scanLocalDocxInputs(body.paths, Boolean(body.excludeMergedOutputs));
  }
  if (cmd === "read_local_docx_base64") {
    const fp = path.resolve(String(body.filePath || "").trim());
    if (!fp.toLowerCase().endsWith(".docx") || !fs.existsSync(fp)) {
      throw new Error(`找不到本地 Word 文档：${fp}`);
    }
    const st = fs.statSync(fp);
    if (!st.isFile() || st.size > 96 * 1024 * 1024) {
      throw new Error(`文档无效或超过 96MB 体积上限：${fp}`);
    }
    return fs.readFileSync(fp).toString("base64");
  }
  if (cmd === "write_local_output_file") {
    const rawOutDir = String(body.outputDir || "").trim();
    const rawRel = String(body.relativePath || "").trim();
    const b64 = String(body.base64 || "");
    if (!rawOutDir || !rawRel) {
      throw new Error("输出保存目录或目标文件名不能为空");
    }
    const outDir = path.resolve(rawOutDir);
    const targetPath = path.resolve(outDir, rawRel);
    const relCheck = path.relative(outDir, targetPath);
    if (!relCheck || relCheck.startsWith("..") || path.isAbsolute(relCheck)) {
      throw new Error(`非法的输出相对路径：${rawRel}`);
    }
    fs.mkdirSync(path.dirname(targetPath), { recursive: true });
    const buf = Buffer.from(b64, "base64");
    const tmpPath = `${targetPath}.tmp-${process.pid}-${crypto.randomBytes(4).toString("hex")}`;
    fs.writeFileSync(tmpPath, buf);
    try {
      fs.renameSync(tmpPath, targetPath);
    } catch {
      try {
        fs.writeFileSync(targetPath, buf);
      } finally {
        if (fs.existsSync(tmpPath)) {
          try {
            fs.unlinkSync(tmpPath);
          } catch {
            // ignore
          }
        }
      }
    }
    return { savedPath: targetPath };
  }
  if (cmd === "open_local_path") {
    const rawTarget = String(body.targetPath || "").trim();
    if (!rawTarget) {
      throw new Error("目录路径为空");
    }
    const resolved = path.resolve(rawTarget);
    let openDir = resolved;
    if (fs.existsSync(resolved)) {
      openDir = fs.statSync(resolved).isDirectory() ? resolved : path.dirname(resolved);
    } else if (body.createIfMissing) {
      fs.mkdirSync(resolved, { recursive: true });
      openDir = resolved;
    } else {
      throw new Error(`目录不存在：${resolved}`);
    }
    if (nativeDialogHooks && typeof nativeDialogHooks.openLocalPath === "function") {
      return nativeDialogHooks.openLocalPath(openDir);
    }
    if (process.platform === "win32") {
      spawn("explorer.exe", [openDir], { detached: true, stdio: "ignore" }).unref();
    } else if (process.platform === "darwin") {
      spawn("open", [openDir], { detached: true, stdio: "ignore" }).unref();
    } else {
      spawn("xdg-open", [openDir], { detached: true, stdio: "ignore" }).unref();
    }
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

const MAX_API_BODY_BYTES = 128 * 1024 * 1024;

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
  if (opts.nativeDialogs && typeof opts.nativeDialogs === "object") {
    nativeDialogHooks = opts.nativeDialogs;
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
