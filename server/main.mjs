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

function getCacheEnHtmlDir() {
  return path.join(getUserDataDir(), ".local-cache", "en-html");
}

const ZH_NUM_TO_ARABIC_SRV = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9, 十: 10 };
const ARABIC_TO_ZH_VOL_SRV = { 1: "卷一", 2: "卷二", 3: "卷三", 4: "卷四", 5: "卷五", 6: "卷六", 7: "卷七", 8: "卷八", 9: "卷九", 10: "卷十" };
const VOL_DEFAULT_META_SRV = {
  1: { zhVolTitle: "神的显现与作工", enVolTitle: "The Appearance and Work of God" },
  2: { zhVolTitle: "关于认识神", enVolTitle: "On Knowing God" },
  3: { zhVolTitle: "末世基督座谈纪要", enVolTitle: "The Discourses of Christ of the Last Days" },
  4: { zhVolTitle: "揭示敌基督", enVolTitle: "Exposing Antichrists" },
  5: { zhVolTitle: "带领工人的职责", enVolTitle: "The Responsibilities of Leaders and Workers" },
  6: { zhVolTitle: "关于追求真理", enVolTitle: "On the Pursuit of the Truth" },
  7: { zhVolTitle: "关于追求真理", enVolTitle: "On the Pursuit of the Truth" },
};

function stripEnPluralSrv(text) {
  if (!text) return text;
  return text
    .replace(/\b(you|your|yours|yourself|yourselves)[ \t]*[（(]\s*(?:s|pl)\.?\s*[)）]/gi, "$1")
    .replace(/([A-Za-z])[（(]\s*pl\.?\s*[)）]/gi, "$1")
    .replace(/\b([Yy]ou|[Yy]our|[Yy]ours)(?:[（(]\s*(?:s|pl)\.?\s*[)）])+/g, "$1")
    .replace(/[（(]\s*s\s*[)）]\s*[（(]\s*pl\s*[)）]/gi, "");
}

function decodeWordHtmlBufSrv(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return new TextDecoder("utf-8").decode(buf.subarray(3));
  }
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(buf.subarray(2));
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    return new TextDecoder("utf-16be").decode(buf.subarray(2));
  }
  const headProbe = buf.subarray(0, Math.min(4096, buf.length)).toString("latin1");
  if (/charset\s*=\s*["']?(?:gb2312|gbk|gb18030)/i.test(headProbe)) {
    return new TextDecoder("gb18030").decode(buf);
  }
  const utf8 = new TextDecoder("utf-8", { fatal: false }).decode(buf);
  if (utf8.slice(0, 4000).includes("\uFFFD")) {
    return new TextDecoder("gb18030").decode(buf);
  }
  return utf8;
}

function decodeHtmlEntitiesSrv(raw) {
  return raw
    .replace(/&nbsp;/gi, " ")
    .replace(/&ldquo;/gi, "“")
    .replace(/&rdquo;/gi, "”")
    .replace(/&lsquo;/gi, "‘")
    .replace(/&rsquo;/gi, "’")
    .replace(/&mdash;/gi, "—")
    .replace(/&ndash;/gi, "–")
    .replace(/&hellip;/gi, "…")
    .replace(/&middot;/gi, "·")
    .replace(/&bull;/gi, "•")
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_m, dec) => {
      const cp = Number.parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex) => {
      const cp = Number.parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : "";
    })
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&amp;/gi, "&");
}

function cleanTdParasSrv(tdHtml, isChinese) {
  const cleaned = tdHtml
    .replace(/<a\b[^>]*class=["']?msocomanchor["']?[^>]*>[\s\S]*?<\/a>/gi, "")
    .replace(/<span\b[^>]*class=["']?MsoCommentReference["']?[^>]*>[\s\S]*?<\/span>/gi, "")
    .replace(/<!\[if[^\]]*\]>[\s\S]*?<!\[endif\]>/gi, "")
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "");
  const blocks = cleaned.replace(/<br\s*\/?>/gi, "\n").split(/<\/(?:p|h[1-6]|div|li)>/gi);
  const paras = [];
  for (const b of blocks) {
    let noTags = decodeHtmlEntitiesSrv(b.replace(/<[^>]+>/g, ""));
    if (isChinese) {
      noTags = noTags
        .replace(/([\u3000-\u9fff\uff00-\uffef“”‘’《》])\r?\n\s*([\u3000-\u9fff\uff00-\uffef“”‘’《》])/g, "$1$2")
        .replace(/\s+/g, " ")
        .trim();
    } else {
      noTags = stripEnPluralSrv(noTags.replace(/\s+/g, " ").trim());
    }
    if (noTags) paras.push(noTags);
  }
  return paras;
}

function parseWordHtmlCompilationSrv(htmlText, fileName) {
  const mainHtml = htmlText.split(/<div\s+style=['"]mso-element:comment-list['"]/i)[0] ?? htmlText;
  const trRegex = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
  const tdRegex = /<td\b[^>]*>([\s\S]*?)<\/td>/gi;

  let currentVol = 1;
  if (/卷七/.test(fileName) && !/带领工人的职责/.test(fileName)) currentVol = 7;
  else if (/带领工人的职责/.test(fileName)) currentVol = 5;
  else if (/揭示敌基督|卷四/.test(fileName)) currentVol = 4;
  else if (/末世基督座谈纪要|卷三/.test(fileName)) currentVol = 3;
  else if (/卷六/.test(fileName)) currentVol = 6;
  else if (/关于认识神|卷二/.test(fileName) && !/神的显现与作工/.test(fileName)) currentVol = 2;

  let vol1SubZh = "";
  let vol1SubEn = "";
  const articles = [];
  let currentArticle = null;
  let seq = 0;

  const startArticle = (zhTitle, enTitle) => {
    const cleanZhT = zhTitle.replace(/\s+/g, " ").trim();
    const cleanEnT = stripEnPluralSrv(enTitle.replace(/\s+/g, " ").trim());
    if (!cleanZhT && !cleanEnT) return;
    const meta = VOL_DEFAULT_META_SRV[currentVol] || { zhVolTitle: "", enVolTitle: "" };
    const zhVolLabel = ARABIC_TO_ZH_VOL_SRV[currentVol] || `卷${currentVol}`;
    const isNumCh = /^第[一二三四五六七八九十百]+篇$/.test(cleanZhT.replace(/\s+/g, ""));
    const zhTitleWithSub =
      currentVol === 1 && vol1SubZh && (isNumCh || cleanZhT === "内容简介")
        ? `${vol1SubZh}・${cleanZhT.replace(/\s+/g, "")}`
        : cleanZhT;
    const enTitleWithSub =
      currentVol === 1 && vol1SubEn && (/^Chapter\s+\d+$/i.test(cleanEnT) || /^Introduction$/i.test(cleanEnT))
        ? `${vol1SubEn}, ${cleanEnT}`
        : cleanEnT;
    const zhBracketCite = meta.zhVolTitle
      ? `《话・${zhVolLabel}　${meta.zhVolTitle}・${zhTitleWithSub}》`
      : `《话・${zhVolLabel}・${zhTitleWithSub}》`;
    const enCore = meta.enVolTitle
      ? `The Word, Vol. ${currentVol}. ${meta.enVolTitle}. ${enTitleWithSub}`
      : `The Word, Vol. ${currentVol}. ${enTitleWithSub}`;
    seq += 1;
    currentArticle = {
      docUrl: `local-en-html://v${currentVol}/${encodeURIComponent(fileName)}#${seq}`,
      volNum: currentVol,
      zhTitle: zhTitleWithSub,
      enTitle: enTitleWithSub,
      zhBracketCite,
      enBracketCite: `(${enCore})`,
      enDashCite: `—${enCore}`,
      paragraphs: [],
    };
    articles.push(currentArticle);
  };

  let trMatch;
  while ((trMatch = trRegex.exec(mainHtml)) !== null) {
    const trInner = trMatch[1];
    tdRegex.lastIndex = 0;
    const td0M = tdRegex.exec(trInner);
    const td1M = tdRegex.exec(trInner);
    if (!td0M || !td1M) continue;
    const zhParas = cleanTdParasSrv(td0M[1], true);
    const enParas = cleanTdParasSrv(td1M[1], false);
    const zhJoined = zhParas.join("\n").trim();
    const enJoined = enParas.join("\n").trim();
    if (!zhJoined && !enJoined) continue;

    const zNoSp = zhJoined.replace(/\s+/g, "");
    const firstZh = (zhParas[0] || "").trim();
    const firstZhNoSp = firstZh.replace(/\s+/g, "");
    const firstEn = (enParas[0] || "").trim();
    let switchedVol = null;
    const mVolZh = /^第([一二三四五六七八九十])卷$/.exec(zNoSp) || /^第([一二三四五六七八九十])卷$/.exec(firstZhNoSp);
    if (mVolZh && ZH_NUM_TO_ARABIC_SRV[mVolZh[1]]) switchedVol = ZH_NUM_TO_ARABIC_SRV[mVolZh[1]];
    else if (zNoSp === "神的显现与作工" || /^The Appearance and Work of God$/i.test(enJoined)) switchedVol = 1;
    else if (zNoSp === "关于认识神" && /^On Knowing God$/i.test(enJoined)) switchedVol = 2;
    else if (zNoSp === "末世基督座谈纪要" || /^The Discourses of Christ of the Last Days$/i.test(enJoined)) switchedVol = 3;
    else if (zNoSp === "揭示敌基督" || /^Exposing Antichrists$/i.test(enJoined)) switchedVol = 4;
    else if (/^带领工人的职责[（(]一[)）]$/.test(firstZhNoSp) && currentVol !== 5) switchedVol = 5;
    else if (zNoSp === "关于追求真理" && /^On the Pursuit of the Truth$/i.test(enJoined)) {
      switchedVol = /卷七|04_/.test(fileName) || currentVol === 5 || currentVol === 7 ? 7 : 6;
    } else if (/^(?:怎样追求真理|什么是追求真理)[（(]/u.test(firstZhNoSp)) {
      if (/卷七|04_/.test(fileName) || currentVol === 5 || currentVol === 7) switchedVol = 7;
      else if (/卷六|02_/.test(fileName) || currentVol === 3 || currentVol === 6) switchedVol = 6;
    }

    if (switchedVol !== null) {
      currentVol = switchedVol;
      if (switchedVol !== 1) {
        vol1SubZh = "";
        vol1SubEn = "";
      }
      if (
        zNoSp === "神的显现与作工" ||
        zNoSp === "关于认识神" ||
        zNoSp === "末世基督座谈纪要" ||
        zNoSp === "揭示敌基督" ||
        zNoSp === "关于追求真理" ||
        /^第[一二三四五六七八九十]+卷$/.test(zNoSp)
      ) {
        continue;
      }
    }

    if (
      zNoSp === "话在肉身显现" ||
      /^The Word Appears in the Flesh$/i.test(enJoined) ||
      /^第[一二三四五六七八九十]+部分$/.test(zNoSp) ||
      /^[（(]\d{4}年\d{1,2}月/.test(zNoSp) ||
      zNoSp === "圣灵向众教会的说话" ||
      zNoSp === "目录"
    ) {
      continue;
    }

    if (currentVol === 1) {
      if (zNoSp === "基督起初的发表") {
        vol1SubZh = "基督起初的发表";
        vol1SubEn = "Utterances of Christ in the Beginning";
        continue;
      }
      if (zNoSp === "神向全宇的说话") {
        vol1SubZh = "神向全宇的说话";
        vol1SubEn = "God’s Words to the Entire Universe";
        continue;
      }
      if (/^附篇[“"]?神向全宇的说话[”"]?的奥秘揭示$/.test(zNoSp)) {
        vol1SubZh = "“神向全宇的说话”的奥秘揭示";
        vol1SubEn = "The Unveiling of the Mysteries of “God’s Words to the Entire Universe”";
        continue;
      }
      if (zNoSp === "第三部分" || /^Part Three$/i.test(enJoined)) {
        vol1SubZh = "";
        vol1SubEn = "";
        continue;
      }
    }

    const hasH = /<h[1-4]\b/i.test(td0M[1]);
    const isCentered = /align=center|text-align:\s*center/i.test(td0M[1]);
    const hasLargeFont = /font-size:\s*(?:13\.5|14|15|16|18|20|22|24)(?:\.0)?pt/i.test(td0M[1]);
    const isKnownCh =
      (/^第[一二三四五六七八九十百]+篇$/.test(zNoSp) && /^Chapter\s+\d+$/i.test(enJoined)) ||
      (/^附篇[一二三四五六七八九十]/.test(zNoSp) && /^Appendix/i.test(enJoined)) ||
      /^(?:带领工人的职责|怎样追求真理|什么是追求真理)[（(][一二三四五六七八九十百\d]+[)）]$/.test(zNoSp) ||
      (/^第[一二三四五六七八九十]+条[\s　]/.test(zhJoined) && /^Item\s+/i.test(enJoined)) ||
      (/<b>/i.test(td0M[1]) && zhJoined.length <= 36 && !/[。，；：]$/.test(zhJoined) && enJoined.length > 0 && enJoined.length <= 140 && !/[.!?;:]$/.test(enJoined));
    const isHeading =
      zhParas.length === 1 &&
      enParas.length <= 1 &&
      zhJoined.length <= 85 &&
      !( !hasH && !isCentered && !hasLargeFont && /[。！]$/.test(zhJoined) ) &&
      (hasH || isCentered || hasLargeFont || isKnownCh);
    const isSubOutline =
      /^(?:\d+\s*[．.]|[（(]\d+[)）]|[①②③④⑤⑥⑦⑧⑨⑩])\s*\S/.test(zhJoined) ||
      (/^(?:[IVX]+\.|[A-Z]\.|[0-9]+\.)\s+/.test(enJoined) && !/^Chapter\s+\d+/i.test(enJoined)) ||
      zhJoined === "附" ||
      /^Supplement:?$/i.test(enJoined) ||
      /^附[\s　]+/.test(zhJoined);

    let topHeading = null;
    if (currentVol === 5) {
      if (/^带领工人的职责[（(][一二三四五六七八九十百\d]+[)）]$/.test(firstZhNoSp)) {
        topHeading = { zhTitle: firstZhNoSp, enTitle: firstEn };
      }
    } else if (currentVol === 6 || currentVol === 7) {
      if (/^(?:什么是追求真理|怎样追求真理)[（(][一二三四五六七八九十百\d]+[)）]$/.test(firstZhNoSp) || firstZhNoSp === "写在前面的话") {
        topHeading = { zhTitle: firstZhNoSp, enTitle: firstEn };
      }
    } else if (currentVol === 4) {
      if (/^第[一二三四五六七八九十百]+条(?:[\s　]|$)/.test(firstZh) || /^附篇[一二三四五六七八九十百\d]/.test(firstZhNoSp) || firstZhNoSp === "写在前面的话") {
        topHeading = { zhTitle: firstZh, enTitle: firstEn };
      }
    } else if (currentVol === 2) {
      if (
        firstZhNoSp === "写在前面的话" ||
        firstZhNoSp === "怎样认识神的性情与神作工要达到的果效" ||
        /^神的作工、神的性情与神自己[一二三四五六七八九十]+$/.test(firstZhNoSp) ||
        /^独一无二的神自己[一二三四五六七八九十]+$/.test(firstZhNoSp) ||
        /^附篇/.test(firstZhNoSp)
      ) {
        topHeading = { zhTitle: firstZh, enTitle: firstEn };
      }
    } else if (isHeading && !isSubOutline) {
      topHeading = { zhTitle: zhJoined, enTitle: enJoined };
    }

    if (topHeading) {
      if (
        currentArticle &&
        currentArticle.paragraphs.length === 0 &&
        /^附篇[一二三四五六七八九十]$/.test(currentArticle.zhTitle.replace(/\s+/g, ""))
      ) {
        currentArticle.zhTitle = `${currentArticle.zhTitle}　${topHeading.zhTitle}`;
        currentArticle.enTitle = `${currentArticle.enTitle.replace(/[:\s]+$/, "")}: ${topHeading.enTitle}`;
        const meta = VOL_DEFAULT_META_SRV[currentVol];
        const zhVolLabel = ARABIC_TO_ZH_VOL_SRV[currentVol] || `卷${currentVol}`;
        currentArticle.zhBracketCite = meta
          ? `《话・${zhVolLabel}　${meta.zhVolTitle}・${currentArticle.zhTitle}》`
          : `《话・${zhVolLabel}・${currentArticle.zhTitle}》`;
        const enCore = meta
          ? `The Word, Vol. ${currentVol}. ${meta.enVolTitle}. ${currentArticle.enTitle}`
          : `The Word, Vol. ${currentVol}. ${currentArticle.enTitle}`;
        currentArticle.enBracketCite = `(${enCore})`;
        currentArticle.enDashCite = `—${enCore}`;
        continue;
      }
      startArticle(topHeading.zhTitle, topHeading.enTitle);
      if (zhParas.length > 1) {
        for (let k = 1; k < zhParas.length; k += 1) {
          currentArticle.paragraphs.push({ chinese: zhParas[k], english: enParas[k] || "" });
        }
      }
      continue;
    }

    if (!currentArticle) startArticle("正文", "Main Text");
    if (zhParas.length === enParas.length && zhParas.length > 1) {
      for (let k = 0; k < zhParas.length; k += 1) {
        currentArticle.paragraphs.push({ chinese: zhParas[k], english: enParas[k] });
      }
    } else {
      currentArticle.paragraphs.push({ chinese: zhParas.join("\n"), english: enParas.join("\n") });
    }
  }

  return articles.filter((a) => a.paragraphs.length > 0);
}

function loadLocalEnHtmlLibrarySrv(rawFolderPath) {
  const folderPath = path.resolve(String(rawFolderPath || "").trim());
  if (!rawFolderPath || !fs.existsSync(folderPath) || !fs.statSync(folderPath).isDirectory()) {
    throw new Error(`找不到本地英文《话在肉身显现》HTML 文件夹：${rawFolderPath}`);
  }
  const entries = fs
    .readdirSync(folderPath, { withFileTypes: true })
    .filter((e) => e.isFile() && /\.(?:html|htm)$/i.test(e.name) && !e.name.startsWith("~$") && !e.name.startsWith("."))
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));

  if (entries.length === 0) {
    throw new Error(`该文件夹内未找到 .html / .htm 文件：${folderPath}`);
  }

  const sigParts = entries.map((e) => {
    const st = fs.statSync(path.join(folderPath, e.name));
    return `${e.name}:${st.size}:${Math.floor(st.mtimeMs)}`;
  });
  const sigHash = crypto.createHash("sha256").update(`${folderPath}|${sigParts.join("|")}`).digest("hex").slice(0, 24);
  const cacheDir = getCacheEnHtmlDir();
  fs.mkdirSync(cacheDir, { recursive: true });
  const cacheFile = path.join(cacheDir, `en-html-${sigHash}.json`);

  if (fs.existsSync(cacheFile)) {
    try {
      return JSON.parse(fs.readFileSync(cacheFile, "utf8"));
    } catch {
      // rebuild cache
    }
  }

  const allArticles = [];
  const fileNames = [];
  for (const ent of entries) {
    const full = path.join(folderPath, ent.name);
    const buf = fs.readFileSync(full);
    const decoded = decodeWordHtmlBufSrv(buf);
    const parsed = parseWordHtmlCompilationSrv(decoded, ent.name);
    allArticles.push(...parsed);
    fileNames.push(ent.name);
  }

  const payload = {
    folderPath,
    fileNames,
    articles: allArticles,
  };
  try {
    fs.writeFileSync(cacheFile, JSON.stringify(payload), "utf8");
  } catch {
    // non-fatal cache write error
  }
  return payload;
}

function scanLocalBatchInputsSrv(rawPaths, allowedExts = [".docx", ".xlsx", ".csv"], excludeGenerated = true) {
  const extSet = new Set(allowedExts.map((e) => String(e).toLowerCase()));
  const files = [];
  const seen = new Set();
  let firstDir = "";

  const isGeneratedFile = (name) => {
    const low = name.toLowerCase();
    return (
      low.endsWith("_已整理.docx") ||
      low.endsWith("_对比稿.docx") ||
      low.endsWith("_已提取.xlsx") ||
      isMergedOutputFileName(name)
    );
  };

  const walkDir = (dirPath) => {
    const baseDirName = path.basename(dirPath);
    if (excludeGenerated && /^(?:已整理_输出|整理输出|output_organized)$/i.test(baseDirName)) {
      return;
    }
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
      } else if (ent.isFile()) {
        const ext = path.extname(ent.name).toLowerCase();
        if (!extSet.has(ext)) continue;
        if (excludeGenerated && isGeneratedFile(ent.name)) continue;
        const normKey = process.platform === "win32" ? full.toLowerCase() : full;
        if (seen.has(normKey)) continue;
        seen.add(normKey);
        const st = fs.statSync(full);
        files.push({
          filePath: full,
          fileName: ent.name,
          parentDir: path.dirname(full),
          ext,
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
    } else if (st.isFile() && !path.basename(resolved).startsWith("~$")) {
      const ext = path.extname(resolved).toLowerCase();
      if (!extSet.has(ext)) continue;
      if (!firstDir) firstDir = path.dirname(resolved);
      const normKey = process.platform === "win32" ? resolved.toLowerCase() : resolved;
      if (seen.has(normKey)) continue;
      seen.add(normKey);
      files.push({
        filePath: resolved,
        fileName: path.basename(resolved),
        parentDir: path.dirname(resolved),
        ext,
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
      });
    }
  }

  return { files, firstDir };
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
  if (cmd === "fetch_public_doc_docx_base64") {
    const did = String(body.documentId || "").trim();
    if (!/^[A-Za-z0-9_-]{15,80}$/.test(did)) {
      throw new Error("无效的 Google 文档 ID");
    }
    const exportUrl = `https://docs.google.com/document/d/${encodeURIComponent(did)}/export?format=docx`;
    const resp = await fetch(exportUrl, { redirect: "follow" });
    if (!resp.ok) {
      throw new Error(`无法匿名导出该 Google 底稿文档 (HTTP ${resp.status})，请在右上角「设置」登录 Google OAuth 授权账号`);
    }
    const ct = resp.headers.get("content-type") || "";
    if (ct.includes("text/html")) {
      throw new Error("该 Google 底稿文档未开启公开链接查看权限，请在右上角「设置」登录已授权的 Google 账号");
    }
    const ab = await resp.arrayBuffer();
    if (ab.byteLength > 48 * 1024 * 1024) {
      throw new Error("Google 文档导出体积超过 48MB 上限");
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
  if (cmd === "pick_local_files") {
    const exts = Array.isArray(body.extensions) && body.extensions.length > 0 ? body.extensions : ["docx", "xlsx", "csv"];
    if (nativeDialogHooks && typeof nativeDialogHooks.pickAnyFiles === "function") {
      return nativeDialogHooks.pickAnyFiles({
        title: body.title,
        defaultDir: body.defaultDir,
        extensions: exts,
      });
    }
    const safeTitle = String(body.title || "选择文件").replace(/'/g, "''");
    const safeDir = body.defaultDir && fs.existsSync(body.defaultDir) ? String(body.defaultDir).replace(/'/g, "''") : "";
    if (process.platform === "win32") {
      const pattern = exts.map((e) => `*.${String(e).replace(/^\./, "")}`).join(";");
      const ps = [
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8",
        "Add-Type -AssemblyName System.Windows.Forms",
        "$top = New-Object System.Windows.Forms.Form",
        "$top.TopMost = $true",
        "$dlg = New-Object System.Windows.Forms.OpenFileDialog",
        `$dlg.Title = '${safeTitle}'`,
        `$dlg.Filter = '支持的文件 (${pattern})|${pattern}'`,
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
    return fallbackPickDocxFiles({ title: body.title, defaultDir: body.defaultDir });
  }
  if (cmd === "scan_local_batch_paths") {
    const allowedExts = Array.isArray(body.allowedExts) ? body.allowedExts : [".docx", ".xlsx", ".csv"];
    return scanLocalBatchInputsSrv(body.paths, allowedExts, body.excludeGenerated !== false);
  }
  if (cmd === "read_local_file_base64") {
    const fp = path.resolve(String(body.filePath || "").trim());
    const ext = path.extname(fp).toLowerCase();
    if (![".docx", ".xlsx", ".csv", ".html", ".htm"].includes(ext) || !fs.existsSync(fp)) {
      throw new Error(`找不到本地文件或不支持的格式：${fp}`);
    }
    const st = fs.statSync(fp);
    if (!st.isFile() || st.size > 128 * 1024 * 1024) {
      throw new Error(`文件无效或超过 128MB 体积上限：${fp}`);
    }
    return fs.readFileSync(fp).toString("base64");
  }
  if (cmd === "load_local_en_html_library") {
    return loadLocalEnHtmlLibrarySrv(body.folderPath);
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
    const rawFallbackDir = String(body.fallbackDir || "").trim();
    const rawRel = String(body.relativePath || "").trim();
    const b64 = String(body.base64 || "");
    if (!rawOutDir || !rawRel) {
      throw new Error("输出保存目录或目标文件名不能为空");
    }

    const resolveWritableOutDir = (candidateRaw, fallbackRaw) => {
      const primary = path.resolve(candidateRaw);
      const primaryRoot = path.parse(primary).root;
      const tryEnsureDir = (baseDir) => {
        const root = path.parse(baseDir).root;
        if (root && !fs.existsSync(root)) {
          throw new Error(`输出盘符不存在：${root}`);
        }
        const destFile = path.resolve(baseDir, rawRel);
        const relCheck = path.relative(baseDir, destFile);
        if (!relCheck || relCheck.startsWith("..") || path.isAbsolute(relCheck)) {
          throw new Error(`非法的输出相对路径：${rawRel}`);
        }
        fs.mkdirSync(path.dirname(destFile), { recursive: true });
        return { baseDir, destFile };
      };

      try {
        if (primaryRoot && !fs.existsSync(primaryRoot)) {
          throw new Error(`盘符 ${primaryRoot} 不存在`);
        }
        const checked = tryEnsureDir(primary);
        return { ...checked, usedFallbackDir: "" };
      } catch (primaryErr) {
        if (fallbackRaw && fallbackRaw !== "浏览器导入" && fallbackRaw !== "拖拽载入") {
          const fb = path.resolve(fallbackRaw);
          if (fb.toLowerCase() !== primary.toLowerCase()) {
            try {
              const fbChecked = tryEnsureDir(fb);
              return { ...fbChecked, usedFallbackDir: fb };
            } catch {
              // fall through to descriptive error below
            }
          }
        }
        const detail = primaryErr instanceof Error ? primaryErr.message : String(primaryErr);
        throw new Error(`无法写入输出保存目录“${primary}”（${detail}），请点击“浏览...”重新选择有效文件夹。`);
      }
    };

    const { destFile: targetPath, usedFallbackDir } = resolveWritableOutDir(rawOutDir, rawFallbackDir);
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
    return { savedPath: targetPath, ...(usedFallbackDir ? { usedFallbackDir } : {}) };
  }
  if (cmd === "open_local_path") {
    const rawTarget = String(body.targetPath || "").trim();
    if (!rawTarget) {
      throw new Error("目录路径为空");
    }
    const resolved = path.resolve(rawTarget);
    const openDirectFile = Boolean(body.openFile);
    const revealInFolder = Boolean(body.revealInFolder);
    let targetToOpen = resolved;
    if (fs.existsSync(resolved)) {
      const isDir = fs.statSync(resolved).isDirectory();
      if (isDir) {
        targetToOpen = resolved;
      } else if (openDirectFile || revealInFolder) {
        targetToOpen = resolved;
      } else {
        targetToOpen = path.dirname(resolved);
      }
    } else if (body.createIfMissing) {
      const root = path.parse(resolved).root;
      if (root && !fs.existsSync(root)) {
        throw new Error(`目录所在盘符不存在：${root}，请重新选择有效的输出保存目录`);
      }
      fs.mkdirSync(resolved, { recursive: true });
      targetToOpen = resolved;
    } else {
      throw new Error(`路径不存在：${resolved}`);
    }
    if (nativeDialogHooks && typeof nativeDialogHooks.openLocalPath === "function") {
      return nativeDialogHooks.openLocalPath(targetToOpen, { revealInFolder });
    }
    if (process.platform === "win32") {
      if (revealInFolder && fs.existsSync(targetToOpen) && !fs.statSync(targetToOpen).isDirectory()) {
        spawn("explorer.exe", ["/select,", targetToOpen], { detached: true, stdio: "ignore" }).unref();
      } else if (openDirectFile && fs.existsSync(targetToOpen) && !fs.statSync(targetToOpen).isDirectory()) {
        spawn("cmd.exe", ["/c", "start", "", targetToOpen], { detached: true, stdio: "ignore" }).unref();
      } else {
        spawn("explorer.exe", [targetToOpen], { detached: true, stdio: "ignore" }).unref();
      }
    } else if (process.platform === "darwin") {
      spawn("open", revealInFolder ? ["-R", targetToOpen] : [targetToOpen], { detached: true, stdio: "ignore" }).unref();
    } else {
      spawn("xdg-open", [targetToOpen], { detached: true, stdio: "ignore" }).unref();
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
  console.log(`剧本转文章已启动: ${launchUrl}`);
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
