import {
  collectQuotedPassagesFromDocxRows,
  precomputeAiExcerptsIntoCatalog,
  repairFlaggedRowsWithAi,
  runWithAbortAndHeartbeat,
} from "../ai/excerpt-extractor";
import { stripLeadingHymnNumber } from "../catalog/citation-parsers";
import type { CloudCatalogLoader } from "../catalog/cloud-loader";
import type { LanguageCatalog } from "../catalog/catalog-types";
import type { HostGender, ProxyVoiceMode } from "../catalog/host-gender-presets";
import { resolvePunctuationRule } from "../catalog/lang-presets";
import { buildEnglishCatalogFromHtmlData } from "../catalog/local-en-html-library";
import { classifyDocxRow, type DocxTableRow, parseRichDocx, type RichDocxDocument } from "../docx/docx-model";
import {
  gridToScriptDocument,
  type ParsedSheetTab,
  readCsvGrid,
  readXlsxAllSheets,
} from "../docx/script-table-reader";
import { findArticleInCatalog, normMatchKey } from "../engine/text-matcher";
import type { GoogleDocsClient } from "../google/docs-client";
import type { GoogleSheetsClient } from "../google/sheets-client";
import { parseGoogleResourceUrl } from "../google/url-parser";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import type { LanguageResourceLinks } from "../types/domain";
import type { PerLanguageSheetColumnConfig } from "../types/schema-config";
import {
  analyzeCandidateFile,
  buildPairedBatchJobs,
  detectLanguageFromFileName,
  extractCorePairingMeta,
  type RawBatchCandidateFile,
} from "../workflows/batch-pairing";
import { runExtractScriptureDoc, runExtractScriptureYtb } from "../workflows/extract-scripture";
import { runReportToArticle } from "../workflows/report-to-article";
import { runScriptToArticle } from "../workflows/script-to-article";
import {
  exportGodWordsTrilingualDocx,
  exportWorkflowResultToDocx,
  exportWorkflowTrackChangesDiffDocx,
} from "../workflows/shared-helpers";
import { runTrilingualUpdate } from "../workflows/trilingual-update";
import type {
  ExtractScriptureMode,
  ExtractScripturePlacementMode,
  ReportKind,
  TrilingualUpdateColumnScope,
  TrilingualUpdateMode,
  WorkflowRunResult,
} from "../workflows/types";
import { icons } from "./icons";
import {
  type BatchQueueJob,
  type BatchWorkflowTabId,
  getAllLanguageNames,
  notifyStateChanged,
  savePrefsToStorage,
  store,
} from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function nowHms(): string {
  const d = new Date();
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function formatDurationSec(ms: number): string {
  const sec = Math.max(0.1, ms / 1000);
  if (sec < 60) return `${sec.toFixed(1)} 秒`;
  const m = Math.floor(sec / 60);
  const rem = Math.round(sec - m * 60);
  return `${m} 分 ${rem} 秒`;
}

function joinLocalSubdir(parentDir: string, subName: string): string {
  if (!parentDir || parentDir === "浏览器导入") return "";
  const sep = parentDir.includes("\\") ? "\\" : "/";
  return `${parentDir.replace(/[\\/]+$/, "")}${sep}${subName}`;
}

function stripFileExt(name: string): string {
  return (name || "").replace(/\.[^.]+$/, "").trim();
}

function downloadFallbackBytes(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1200);
}

function buildCsvBytes(rows: string[][]): Uint8Array {
  const csv = rows
    .map((r) =>
      r
        .map((c) => {
          const s = c ?? "";
          return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
        })
        .join(","),
    )
    .join("\r\n");
  return new TextEncoder().encode(`\uFEFF${csv}`);
}

let candidateSeq = 1;
function nextCandidateId(): string {
  return `cand_${Date.now()}_${candidateSeq++}`;
}

let jobSeq = 1;
function nextJobId(): string {
  return `bjob_${Date.now()}_${jobSeq++}`;
}

interface DroppedBrowserItem {
  file: File;
  virtualDir: string;
}

const ALLOWED_EXT_RE = /\.(?:docx|xlsx|csv)$/i;

async function readWebkitBatchEntryRecursive(
  entry: FileSystemEntry,
  parentDir: string,
  out: DroppedBrowserItem[],
): Promise<void> {
  if (!entry || entry.name.startsWith("~$") || entry.name.startsWith(".")) return;
  if (entry.isFile) {
    const fe = entry as FileSystemFileEntry;
    const f = await new Promise<File | null>((resolve) => {
      fe.file(
        (file) => resolve(file),
        () => resolve(null),
      );
    });
    if (f && ALLOWED_EXT_RE.test(f.name) && !f.name.startsWith("~$")) {
      out.push({ file: f, virtualDir: parentDir || "浏览器导入" });
    }
    return;
  }
  if (entry.isDirectory) {
    if (entry.name === "已整理_输出") return;
    const de = entry as FileSystemDirectoryEntry;
    const nextDir = parentDir ? `${parentDir}/${entry.name}` : entry.name;
    const reader = de.createReader();
    const entries: FileSystemEntry[] = [];
    while (true) {
      const chunk = await new Promise<FileSystemEntry[]>((resolve) => {
        reader.readEntries(
          (list) => resolve(list || []),
          () => resolve([]),
        );
      });
      if (chunk.length === 0) break;
      entries.push(...chunk);
    }
    entries.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    for (const child of entries) {
      await readWebkitBatchEntryRecursive(child, nextDir, out);
    }
  }
}

async function extractDroppedBatchFiles(dt: DataTransfer): Promise<RawBatchCandidateFile[]> {
  const rawFiles = Array.from(dt.files || []);
  const webkitEntries: FileSystemEntry[] = [];
  if (dt.items) {
    for (let i = 0; i < dt.items.length; i += 1) {
      const it = dt.items[i];
      if (it.kind !== "file") continue;
      const entry = (
        it as DataTransferItem & { webkitGetAsEntry?: () => FileSystemEntry | null }
      ).webkitGetAsEntry?.();
      if (entry) webkitEntries.push(entry);
    }
  }

  const localPaths: string[] = [];
  const seenPaths = new Set<string>();
  for (const f of rawFiles) {
    const p = hostBridge.getDroppedFilePath(f);
    if (p && !seenPaths.has(p.toLowerCase())) {
      seenPaths.add(p.toLowerCase());
      localPaths.push(p);
    }
  }

  if (localPaths.length > 0 && localPaths.length >= Math.max(1, webkitEntries.length)) {
    const scanned = await hostBridge.scanLocalBatchPaths(localPaths, [".docx", ".xlsx", ".csv"], true);
    return scanned.files.map((sf) => ({
      id: nextCandidateId(),
      fileName: sf.fileName,
      filePath: sf.filePath,
      parentDir: sf.parentDir,
      ext: sf.ext.toLowerCase() as ".docx" | ".xlsx" | ".csv",
    }));
  }

  const browserItems: DroppedBrowserItem[] = [];
  if (webkitEntries.length > 0) {
    for (const entry of webkitEntries) {
      await readWebkitBatchEntryRecursive(entry, "", browserItems);
    }
  } else {
    for (const f of rawFiles) {
      if (ALLOWED_EXT_RE.test(f.name) && !f.name.startsWith("~$")) {
        browserItems.push({ file: f, virtualDir: "浏览器导入" });
      }
    }
  }

  return browserItems.map((bi) => {
    const mExt = /\.(docx|xlsx|csv)$/i.exec(bi.file.name);
    const ext = (mExt ? `.${mExt[1].toLowerCase()}` : ".docx") as ".docx" | ".xlsx" | ".csv";
    return {
      id: nextCandidateId(),
      fileName: bi.file.name,
      parentDir: bi.virtualDir,
      ext,
      browserFile: bi.file,
    };
  });
}

async function readCandidateBytes(cand: RawBatchCandidateFile): Promise<Uint8Array> {
  if (cand.browserFile) {
    return new Uint8Array(await cand.browserFile.arrayBuffer());
  }
  if (cand.filePath) {
    return hostBridge.readLocalFileBytes(cand.filePath);
  }
  throw new Error(`无法读取文件：${cand.fileName}`);
}

async function parseCandidateDocx(cand: RawBatchCandidateFile): Promise<RichDocxDocument> {
  const bytes = await readCandidateBytes(cand);
  return parseRichDocx(bytes);
}

async function parseCandidateSheets(cand: RawBatchCandidateFile): Promise<ParsedSheetTab[]> {
  const bytes = await readCandidateBytes(cand);
  if (cand.ext === ".csv") {
    const txt = new TextDecoder("utf-8").decode(bytes);
    return [{ name: cand.fileName, rows: readCsvGrid(txt) }];
  }
  const sheets = await readXlsxAllSheets(bytes);
  if (sheets.length === 0) throw new Error(`表格 ${cand.fileName} 中没有可读取的工作表`);
  return sheets;
}

function appendJobLog(job: BatchQueueJob, level: "info" | "warn" | "error", message: string): void {
  job.logs.push({
    ts: nowHms(),
    level,
    message,
  });
}

function checkJobMissingRequirement(job: BatchQueueJob): string {
  if (job.tabId === "script-to-article" || job.tabId === "report-to-article") {
    if (!job.baseDocxFile && !job.scriptFile && !job.onlineScriptUrl) {
      return "缺少中英底稿 Word 与剧本表格";
    }
    if (!job.baseDocxFile) return "待补选中英底稿 (.docx)";
    if (!job.scriptFile && !job.onlineScriptUrl) return "待补选剧本表格 (.xlsx/.csv)";
    return "";
  }
  if (job.tabId === "trilingual-update") {
    if (!job.oldDocxFile && !job.baseDocxFile) {
      return "待选择待更新 Word 稿件 (.docx)";
    }
    if (store.tuMode === "dialogue_and_scripture" && !job.scriptFile && !job.onlineScriptUrl) {
      return "完整更新模式需补选新版剧本 (.xlsx/.csv)";
    }
    return "";
  }
  // extract-scripture
  if (store.esMode === "ytb_excerpts") {
    if (!job.scriptFile && !job.onlineScriptUrl) return "待选择 YTB 选段表 (.xlsx/.csv)";
    return "";
  }
  if (!job.baseDocxFile && !job.oldDocxFile) return "待选择底稿 Word (.docx)";
  return "";
}

export interface BatchWorkspaceServices {
  sheetsClient: GoogleSheetsClient;
  docsClient: GoogleDocsClient;
  catalogLoader: CloudCatalogLoader;
  buildMergedLinksForLang: (langName: string) => LanguageResourceLinks;
  getMergedColsForLang: (langName: string) => Partial<PerLanguageSheetColumnConfig> | undefined;
  fetchGoogleSheetTabs: (rawUrl: string) => Promise<{ title: string; sheets: ParsedSheetTab[] }>;
}

let activeRunningCount = 0;
let liveTickTimer: ReturnType<typeof setInterval> | null = null;
const inFlightCatalogPromises = new Map<string, Promise<LanguageCatalog | undefined>>();
let inFlightEnHtmlPromise: Promise<LanguageCatalog | null> | null = null;
let logFilterLevel: "all" | "warn" | "error" = "all";
let logAutoScroll = true;

export function renderBatchWorkspace(
  container: HTMLElement,
  logDialog: HTMLDialogElement,
  tabId: BatchWorkflowTabId,
  services: BatchWorkspaceServices,
): void {
  const jobs = store.batchJobsByTab[tabId];

  const refreshLogDialogIfOpen = () => {
    if (!logDialog.open || !store.activeLogDialogJobId) return;
    const targetJob = (Object.values(store.batchJobsByTab).flat() as BatchQueueJob[]).find(
      (j) => j.id === store.activeLogDialogJobId,
    );
    if (!targetJob) return;
    renderJobLogModalBody(targetJob);
  };

  const renderJobLogModalBody = (job: BatchQueueJob) => {
    const warnCount = job.logs.filter((l) => l.level === "warn").length;
    const errCount = job.logs.filter((l) => l.level === "error").length;
    const filtered = job.logs.filter((l) => {
      if (logFilterLevel === "warn") return l.level === "warn";
      if (logFilterLevel === "error") return l.level === "error";
      return true;
    });

    const curElapsed =
      job.status === "running" && job.startedAtMs ? Date.now() - job.startedAtMs : job.elapsedMs;
    const statusText =
      job.status === "running"
        ? `处理中 (${job.stageCurrent}/${job.stageTotal}) · 已运行 ${formatDurationSec(curElapsed)}`
        : job.status === "done"
          ? `已完成 · 实际用时 ${formatDurationSec(job.elapsedMs)}`
          : job.status === "stopped"
            ? `已停止 · 耗时 ${formatDurationSec(job.elapsedMs)}`
            : job.status === "failed"
              ? `失败 · 耗时 ${formatDurationSec(job.elapsedMs)}`
              : job.status === "queued"
                ? "排队等待中"
                : "等待开始";

    // If modal structure is already mounted for this job, update counts + viewport in place so scrolling/focus is preserved!
    const existingViewport = logDialog.querySelector<HTMLElement>("#job-log-viewport");
    if (existingViewport && logDialog.dataset.jobId === job.id) {
      const badgeEl = logDialog.querySelector<HTMLElement>("#job-log-status-badge");
      if (badgeEl) badgeEl.textContent = statusText;
      const btnAll = logDialog.querySelector<HTMLButtonElement>("[data-log-filter='all']");
      const btnWarn = logDialog.querySelector<HTMLButtonElement>("[data-log-filter='warn']");
      const btnErr = logDialog.querySelector<HTMLButtonElement>("[data-log-filter='error']");
      if (btnAll) btnAll.textContent = `全部 (${job.logs.length})`;
      if (btnWarn) btnWarn.textContent = `提醒 (${warnCount})`;
      if (btnErr) btnErr.textContent = `出错 (${errCount})`;

      existingViewport.innerHTML =
        filtered.length === 0
          ? `<span style="color:var(--text-muted);">暂无符合当前筛选条件的日志记录。</span>`
          : filtered
              .map((l) => {
                const cls =
                  l.level === "error"
                    ? "job-log-line-error"
                    : l.level === "warn"
                      ? "job-log-line-warn"
                      : "";
                const tag = l.level === "error" ? "出错" : l.level === "warn" ? "提醒" : "信息";
                return `<div class="${cls}">[${esc(l.ts)}] [${tag}] ${esc(l.message)}</div>`;
              })
              .join("");
      if (logAutoScroll) {
        existingViewport.scrollTop = existingViewport.scrollHeight;
      }
      return;
    }

    logDialog.dataset.jobId = job.id;
    logDialog.innerHTML = `
      <div class="dialog-header">
        <div style="min-inline-size:0;">
          <h1 id="dlg-job-log-title" class="dialog-title" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">任务日志 — ${esc(job.title)}</h1>
          <div id="job-log-status-badge" class="field-hint" style="margin-top:0.15rem;">${esc(statusText)}</div>
        </div>
        <button type="button" class="seg-option" data-close-log-dlg aria-label="关闭日志弹窗">${icons.close}</button>
      </div>
      <div class="dialog-body">
        <div class="job-log-toolbar">
          <div class="segmented-group" role="group" aria-label="日志级别筛选">
            <button type="button" class="seg-option" data-log-filter="all" aria-pressed="${logFilterLevel === "all"}">全部 (${job.logs.length})</button>
            <button type="button" class="seg-option" data-log-filter="warn" aria-pressed="${logFilterLevel === "warn"}">提醒 (${warnCount})</button>
            <button type="button" class="seg-option" data-log-filter="error" aria-pressed="${logFilterLevel === "error"}">出错 (${errCount})</button>
          </div>
          <div class="btn-row-compact">
            <label class="checkbox-row" style="font-size:var(--text-xs);">
              <input type="checkbox" id="chk-log-autoscroll" ${logAutoScroll ? "checked" : ""} />
              <span>自动滚动</span>
            </label>
            <button type="button" id="btn-copy-job-logs" class="btn btn-compact">复制日志</button>
          </div>
        </div>
        <div id="job-log-viewport" class="job-log-viewport"></div>
      </div>
      <div class="dialog-footer">
        <button type="button" class="btn btn-primary" data-close-log-dlg autofocus>关闭</button>
      </div>
    `;

    logDialog.querySelectorAll<HTMLButtonElement>("[data-close-log-dlg]").forEach((btn) => {
      btn.addEventListener("click", () => logDialog.close());
    });

    logDialog.querySelectorAll<HTMLButtonElement>("[data-log-filter]").forEach((btn) => {
      btn.addEventListener("click", () => {
        logFilterLevel = (btn.dataset.logFilter as "all" | "warn" | "error") || "all";
        logDialog.dataset.jobId = "";
        renderJobLogModalBody(job);
      });
    });

    logDialog.querySelector<HTMLInputElement>("#chk-log-autoscroll")?.addEventListener("change", (e) => {
      logAutoScroll = (e.target as HTMLInputElement).checked;
    });

    logDialog.querySelector<HTMLButtonElement>("#btn-copy-job-logs")?.addEventListener("click", async (e) => {
      const btn = e.currentTarget as HTMLButtonElement;
      const plain = job.logs
        .map((l) => `[${l.ts}] [${l.level.toUpperCase()}] ${l.message}`)
        .join("\n");
      try {
        await navigator.clipboard.writeText(plain || "无日志");
        btn.textContent = "已复制";
        setTimeout(() => {
          btn.textContent = "复制日志";
        }, 1500);
      } catch {
        alert("复制失败，请手动选中复制");
      }
    });

    renderJobLogModalBody(job);
  };

  const openJobLogDialog = (job: BatchQueueJob) => {
    store.activeLogDialogJobId = job.id;
    logDialog.dataset.jobId = "";
    renderJobLogModalBody(job);
    if (!logDialog.open) {
      logDialog.showModal();
    }
  };

  const updateLiveDomCellsOnly = () => {
    const allTabsJobs = Object.values(store.batchJobsByTab).flat() as BatchQueueJob[];
    const anyRunning = allTabsJobs.some((j) => j.status === "running" || j.status === "queued");
    if (!anyRunning && liveTickTimer) {
      clearInterval(liveTickTimer);
      liveTickTimer = null;
    }

    container.querySelectorAll<HTMLElement>("[data-live-status-job]").forEach((cell) => {
      const jid = cell.dataset.liveStatusJob;
      const job = jobs.find((x) => x.id === jid);
      if (!job) return;
      if (job.status === "running" && job.startedAtMs) {
        const elap = Date.now() - job.startedAtMs;
        const lineEl = cell.querySelector<HTMLElement>(".js-live-elapsed");
        if (lineEl) {
          lineEl.textContent = `处理中 (${job.stageCurrent}/${job.stageTotal}) · ${formatDurationSec(elap)}`;
        }
        const subEl = cell.querySelector<HTMLElement>(".js-live-stage");
        if (subEl) {
          subEl.textContent = job.stageLabel;
        }
        const fillEl = cell.querySelector<HTMLElement>(".js-live-fill");
        if (fillEl) {
          const pct = Math.max(8, Math.min(96, Math.round((job.stageCurrent / Math.max(1, job.stageTotal)) * 100)));
          fillEl.style.inlineSize = `${pct}%`;
        }
      }
    });

    refreshLogDialogIfOpen();
  };

  const ensureLiveTickTimer = () => {
    if (liveTickTimer) return;
    liveTickTimer = setInterval(updateLiveDomCellsOnly, 1000);
  };

  const ensureLocalEnHtmlLoaded = async (
    onLog: (lv: "info" | "warn" | "error", msg: string) => void,
  ): Promise<LanguageCatalog | null> => {
    const dir = store.localEnHtmlDir.trim();
    if (!dir) return null;
    if (store.enHtmlCatalog && store.enHtmlLoadedDir === dir) {
      return store.enHtmlCatalog;
    }
    if (!inFlightEnHtmlPromise) {
      onLog("info", `正在索引本地英文《话在肉身显现》最新稿 HTML 库：${dir}`);
      inFlightEnHtmlPromise = hostBridge
        .loadLocalEnHtmlLibrary(dir)
        .then((payload) => {
          const built = buildEnglishCatalogFromHtmlData(payload);
          store.enHtmlCatalog = built;
          store.enHtmlLoadedDir = dir;
          store.enHtmlArticleCount = payload.articles.length;
          return built;
        })
        .finally(() => {
          inFlightEnHtmlPromise = null;
        });
    }
    const cat = await inFlightEnHtmlPromise;
    if (cat) {
      onLog("info", `本地英文 HTML 神话库已就绪（共 ${cat.articles.length} 篇）`);
    }
    return cat;
  };

  const ensureLanguageCatalogForBatch = async (
    langName: string,
    onLog: (lv: "info" | "warn" | "error", msg: string) => void,
    signal?: AbortSignal,
  ): Promise<LanguageCatalog | undefined> => {
    const rule = resolvePunctuationRule(langName, store.customRules);

    // If English and local HTML compilation folder is configured, build/merge from local HTML library!
    if (rule.langCode === "en" && store.localEnHtmlDir.trim()) {
      const localEnCat = await ensureLocalEnHtmlLoaded(onLog);
      if (localEnCat) {
        const existing = store.catalogsByLang[langName] || store.catalogsByLang[rule.langName];
        if (!existing) {
          store.catalogsByLang[langName] = localEnCat;
          store.catalogsByLang[rule.langName] = localEnCat;
          return localEnCat;
        }
        // Merge local HTML single-articles into existing cloud English catalog (for Bible/Hymns)
        if (existing.articleDocsCache.size < localEnCat.articleDocsCache.size) {
          existing.articles = localEnCat.articles;
          for (const [k, v] of localEnCat.articleDocsCache.entries()) {
            existing.articleDocsCache.set(k, v);
          }
        }
        return existing;
      }
    }

    const existingCat = store.catalogsByLang[langName] || store.catalogsByLang[rule.langName];
    if (existingCat) return existingCat;

    const links = services.buildMergedLinksForLang(langName);
    const hasCloud = Boolean(
      links.articleCatalogUrl ||
        links.specialCitationsUrl ||
        links.bibleSheetUrl ||
        links.idiomSheetUrl ||
        links.wordHymnDirUrl ||
        links.churchHymnDirUrl ||
        links.hymnSheetUrl ||
        links.fellowshipDocUrl,
    );
    if (!hasCloud) {
      onLog("warn", `尚未配置「${rule.langName}」云端资料表链接，将按本地离线模式运行`);
      return undefined;
    }
    if (!store.auth.authorized) {
      onLog("warn", `已配置「${rule.langName}」云端链接，但未登录 Google 账号授权，将按离线模式运行`);
      return undefined;
    }

    let pending = inFlightCatalogPromises.get(rule.langName);
    if (!pending) {
      pending = (async () => {
        onLog("info", `正在从云端拉取「${rule.langName}」最新资料汇总表...`);
        const langCols = services.getMergedColsForLang(langName);
        const cat = await services.catalogLoader.buildLanguageCatalog(links, rule, {
          sharedSheets: store.cloudConfig?.sharedSheets,
          langCols,
        });
        if (links.fellowshipDocUrl && parseGoogleResourceUrl(links.fellowshipDocUrl, "doc")) {
          try {
            const paras = await services.catalogLoader.loadArticleManuscript(links.fellowshipDocUrl, langCols);
            cat.fellowshipDocsCache = cat.fellowshipDocsCache ?? new Map();
            cat.fellowshipDocsCache.set(links.fellowshipDocUrl, paras);
          } catch (err) {
            onLog("warn", `零散片段/神的交通拉取失败：${err instanceof Error ? err.message : String(err)}`);
          }
        }
        store.catalogsByLang[langName] = cat;
        store.catalogsByLang[rule.langName] = cat;
        return cat;
      })().finally(() => {
        inFlightCatalogPromises.delete(rule.langName);
      });
      inFlightCatalogPromises.set(rule.langName, pending);
    }

    return runWithAbortAndHeartbeat(() => pending!, {
      signal,
      waitLabel: `「${rule.langName}」云端资料表`,
      onHeartbeat: (_s, msg) => onLog("info", msg),
    });
  };

  const preloadArticlesForJob = async (
    catalog: LanguageCatalog | undefined,
    langName: string,
    hints: string[],
    rowsForHymnsAndFallback: DocxTableRow[],
    onLog: (lv: "info" | "warn" | "error", msg: string) => void,
    signal?: AbortSignal,
  ): Promise<void> => {
    if (!catalog) return;
    const rule = resolvePunctuationRule(langName, store.customRules);
    // Local HTML English catalog already has all articles pre-populated in articleDocsCache (`local-html://...`)
    const langCols = services.getMergedColsForLang(langName);
    const urlsToFetch = new Set<string>();

    for (const hint of hints) {
      if (!hint) continue;
      const bracketMatches = [...hint.matchAll(/《[^》]+》/g)].map((m) => m[0]);
      const probes = bracketMatches.length > 0 ? bracketMatches : hint.includes("《") ? [hint] : [];
      for (const p of probes) {
        const entry = findArticleInCatalog(catalog.articles, p, p, p);
        if (!entry) continue;
        const candidateUrls = [
          ...(entry.docUrl ? [entry.docUrl] : []),
          ...(entry.childDocUrls ?? []),
        ];
        for (const u of candidateUrls) {
          if (!u.startsWith("local-html://") && !catalog.articleDocsCache.has(u)) {
            urlsToFetch.add(u);
          }
        }
      }
    }

    if (urlsToFetch.size > 0 && store.auth.authorized) {
      const list = [...urlsToFetch];
      onLog("info", `正在从云端并发拉取本篇引用的 ${list.length} 篇单篇文档...`);
      let nextIdx = 0;
      let okCount = 0;
      const workers = Array.from({ length: Math.min(4, list.length) }, async () => {
        while (nextIdx < list.length) {
          if (signal?.aborted) throw new Error("任务已手动停止");
          const idx = nextIdx++;
          const u = list[idx];
          try {
            const paras = await runWithAbortAndHeartbeat(
              () => services.catalogLoader.loadArticleManuscript(u, langCols),
              {
                signal,
                waitLabel: `云端单篇文档 (${idx + 1}/${list.length})`,
                onHeartbeat: (_s, msg) => onLog("info", msg),
              },
            );
            catalog.articleDocsCache.set(u, paras);
            if (paras.length > 0) okCount += 1;
          } catch (err) {
            if (signal?.aborted) throw new Error("任务已手动停止");
            onLog("warn", `单篇文档拉取失败 (${u.slice(0, 48)})：${err instanceof Error ? err.message : String(err)}`);
          }
        }
      });
      await Promise.all(workers);
      onLog("info", `云端单篇拉取完成：成功 ${okCount}/${list.length} 篇`);
    }

    // Preload hymns if needed
    if (rowsForHymnsAndFallback.length > 0 && catalog.hymns.length > 0 && store.auth.authorized) {
      const hymnTitleRows = rowsForHymnsAndFallback.filter((r) => classifyDocxRow(r) === "hymn_title");
      for (const hr of hymnTitleRows) {
        if (signal?.aborted) throw new Error("任务已手动停止");
        const cleanZh = normMatchKey(stripLeadingHymnNumber(hr.cells[0]?.text ?? ""));
        const cleanEn = normMatchKey(stripLeadingHymnNumber(hr.cells[1]?.text ?? ""));
        const hit = catalog.hymns.find(
          (h) =>
            (cleanZh && normMatchKey(stripLeadingHymnNumber(h.zhTitle)) === cleanZh) ||
            (cleanEn && normMatchKey(stripLeadingHymnNumber(h.enTitle)) === cleanEn),
        );
        if (hit?.docUrl && hit.lines.length === 0) {
          try {
            hit.lines = await services.catalogLoader.loadArticleManuscript(hit.docUrl, langCols);
          } catch {
            // ignore non-fatal hymn fetch failure
          }
        }
      }
    }

    // Fallback Drive full-text search for uncited quotes (skip for local English HTML catalog)
    if (rowsForHymnsAndFallback.length > 0 && store.auth.authorized && rule.langCode !== "en") {
      const probes: string[] = [];
      for (const r of rowsForHymnsAndFallback) {
        const sem = classifyDocxRow(r);
        if (sem !== "god_words" && sem !== "mixed_god_words") continue;
        const zh = r.cells[0]?.text ?? "";
        const en = r.cells[1]?.text ?? "";
        if (/《话[・·]|the\s+word,\s*vol\./i.test(`${zh} ${en}`)) continue;
        const cleaned = zh
          .replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*[“"]?/, "")
          .replace(/[”"。！？!?]/g, "")
          .trim();
        if (cleaned.length >= 12) probes.push(cleaned.slice(0, 22));
        if (probes.length >= 2) break;
      }
      for (const probe of probes) {
        if (signal?.aborted) throw new Error("任务已手动停止");
        try {
          const files = await services.docsClient.searchDriveFilesByFullText(probe, 2);
          for (const f of files) {
            const fakeUrl = f.webViewLink || `https://docs.google.com/document/d/${f.id}/edit`;
            if (!catalog.articleDocsCache.has(fakeUrl)) {
              const paras = await services.docsClient.fetchArticleParagraphs(f.id);
              if (paras.length > 0) catalog.articleDocsCache.set(fakeUrl, paras);
            }
          }
        } catch {
          // non-fatal
        }
      }
    }
  };

  const executeSingleBatchJob = async (job: BatchQueueJob): Promise<void> => {
    const ctrl = job.abortController ?? new AbortController();
    job.abortController = ctrl;
    const signal = ctrl.signal;
    job.status = "running";
    job.queuePosition = undefined;
    job.startedAtMs = Date.now();
    job.elapsedMs = 0;
    job.stageTotal = 4;
    job.stageCurrent = 1;
    job.stageLabel = "正在读取源文件并检查语种配置...";
    job.errorMsg = undefined;
    job.savedOutputPath = undefined;
    job.savedDiffPath = undefined;

    const log = (lv: "info" | "warn" | "error", msg: string) => {
      appendJobLog(job, lv, msg);
      refreshLogDialogIfOpen();
    };

    log("info", `▶ 开始处理任务「${job.title}」（语种：${job.langName}）`);
    notifyStateChanged();

    try {
      const missingMsg = checkJobMissingRequirement(job);
      if (missingMsg) {
        throw new Error(missingMsg);
      }

      const isTuTwoCol =
        job.tabId === "trilingual-update" &&
        (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");
      const effectiveLang = isTuTwoCol ? "英文" : job.langName || store.targetLanguage;
      const rule = resolvePunctuationRule(effectiveLang, store.customRules);

      // Load Cloud Config once if URL is configured & not yet loaded
      if (store.cloudConfigUrl && !store.cloudConfig && store.auth.authorized) {
        log("info", "正在同步云端总配置表...");
        store.cloudConfig = await services.catalogLoader.loadCloudWorkspaceConfig(store.cloudConfigUrl);
        if (store.cloudConfig.rules?.length) {
          store.customRules = store.cloudConfig.rules;
        }
      }

      // Stage 1: Parse local/online files & sync language catalog in parallel
      const [sharedCatalog, localEnHtmlCat] = await Promise.all([
        ensureLanguageCatalogForBatch(effectiveLang, log, signal),
        job.tabId === "trilingual-update" || rule.langCode === "en"
          ? ensureLocalEnHtmlLoaded(log)
          : Promise.resolve(null),
      ]);
      if (signal.aborted) throw new Error("任务已手动停止");

      // Create an isolated AI excerpt cache view per job while sharing read-only article/bible tables
      const jobCatalog: LanguageCatalog | undefined = sharedCatalog
        ? {
            ...sharedCatalog,
            aiVerifiedExcerpts: new Map(sharedCatalog.aiVerifiedExcerpts ?? []),
          }
        : rule.langCode === "en" && localEnHtmlCat
          ? {
              ...localEnHtmlCat,
              aiVerifiedExcerpts: new Map(localEnHtmlCat.aiVerifiedExcerpts ?? []),
            }
          : undefined;

      const resolveScriptDocForJob = async () => {
        let sheets: ParsedSheetTab[] = [];
        let srcName = "";
        if (job.scriptFile) {
          sheets = await parseCandidateSheets(job.scriptFile);
          srcName = job.scriptFile.fileName;
        } else if (job.onlineScriptUrl) {
          log("info", `正在拉取在线 Google 表格：${job.onlineScriptUrl}`);
          const fetched = await services.fetchGoogleSheetTabs(job.onlineScriptUrl);
          sheets = fetched.sheets;
          srcName = fetched.title;
        }
        const isNonCompanionMain = (name: string) =>
          !/^(?:caption|intro|简介|片尾|图解|youtube|时间点)/i.test(name.trim());
        const preferred =
          (job.selectedSheetName && sheets.find((s) => s.name === job.selectedSheetName)) ||
          sheets.find((s) => /^script(?:-ing)?$/i.test(s.name.trim())) ||
          sheets.find((s) => isNonCompanionMain(s.name) && /书稿分行稿|分行稿|script|正片|定稿|final/i.test(s.name)) ||
          sheets.find((s) => isNonCompanionMain(s.name)) ||
          sheets[0];
        if (!preferred) throw new Error("未找到可用的剧本工作表");
        log("info", `已读取表格 ${srcName} [${preferred.name}]（${preferred.rows.length} 行）`);
        return {
          fileName: srcName,
          sheet: preferred,
          allSheets: sheets,
          scriptDoc: gridToScriptDocument(
            srcName,
            preferred.rows,
            sheets.map((s) => s.name),
            preferred.name,
          ),
        };
      };

      const aiOpts = {
        enabled: store.geminiEnabled,
        hasKeys: store.geminiSummary.count > 0,
        model: store.geminiModel,
        rotation: store.geminiRotation,
        signal,
        onLog: log,
        onProgress: (doneB: number, totalB: number) => {
          job.stageLabel = `Gemini AI 精准对齐神的话 (${doneB}/${totalB})...`;
        },
      };

      let result: WorkflowRunResult;
      let primaryInputName = job.title;

      if (job.tabId === "script-to-article") {
        const [tplDoc, loadedScript] = await Promise.all([
          parseCandidateDocx(job.baseDocxFile!),
          resolveScriptDocForJob(),
        ]);
        primaryInputName = stripFileExt(job.baseDocxFile!.fileName);
        log("info", `已解析中英底稿 ${job.baseDocxFile!.fileName}（${tplDoc.rows.length} 行）`);

        job.stageCurrent = 2;
        job.stageLabel = "正在拉取本篇引用的单篇文档与诗歌...";
        notifyStateChanged();
        await preloadArticlesForJob(
          jobCatalog,
          effectiveLang,
          tplDoc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
          tplDoc.rows,
          log,
          signal,
        );

        job.stageCurrent = 3;
        job.stageLabel = "正在执行 AI 片段对齐与剧转文排版...";
        notifyStateChanged();
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(tplDoc.rows),
          jobCatalog,
          rule,
          aiOpts,
        );
        result = runScriptToArticle({
          langName: effectiveLang,
          rule,
          templateDocx: tplDoc,
          scriptDoc: loadedScript.scriptDoc,
          catalog: jobCatalog,
          specialProfiles: store.specialProfiles,
          dropEnglishColumn: store.s2aDropEnglishColumn,
        });
      } else if (job.tabId === "trilingual-update") {
        const primaryDocCand = job.oldDocxFile ?? job.baseDocxFile!;
        primaryInputName = stripFileExt(primaryDocCand.fileName);
        const [oldDoc, optBaseDoc, optScript] = await Promise.all([
          parseCandidateDocx(primaryDocCand),
          job.oldDocxFile && job.baseDocxFile
            ? parseCandidateDocx(job.baseDocxFile)
            : Promise.resolve(undefined),
          store.tuMode === "dialogue_and_scripture" && (job.scriptFile || job.onlineScriptUrl)
            ? resolveScriptDocForJob()
            : Promise.resolve(undefined),
        ]);
        const effectiveBase = isTuTwoCol ? oldDoc : (optBaseDoc ?? oldDoc);
        log(
          "info",
          `已解析待更新稿 ${primaryDocCand.fileName}（${oldDoc.rows.length} 行 · ${oldDoc.tableColumnCount} 列）${
            optBaseDoc ? `，已配对中英底稿 ${job.baseDocxFile!.fileName}` : ""
          }`,
        );

        job.stageCurrent = 2;
        job.stageLabel = "正在拉取本篇引用的最新单篇文档...";
        notifyStateChanged();
        await preloadArticlesForJob(
          jobCatalog,
          effectiveLang,
          effectiveBase.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
          effectiveBase.rows,
          log,
          signal,
        );

        job.stageCurrent = 3;
        job.stageLabel = `正在执行更新（圣经更新：${store.tuUpdateBible ? "开启" : "关闭"}）...`;
        notifyStateChanged();
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(effectiveBase.rows),
          jobCatalog,
          rule,
          aiOpts,
        );
        result = runTrilingualUpdate({
          mode: store.tuMode,
          columnScope: store.tuColumnScope,
          updateBible: store.tuUpdateBible,
          langName: effectiveLang,
          rule,
          oldTrilingualDocx: oldDoc,
          zhEnBaseDocx: effectiveBase,
          newScriptDoc: optScript?.scriptDoc,
          catalog: jobCatalog,
          enHtmlCatalog: localEnHtmlCat ?? undefined,
          specialProfiles: store.specialProfiles,
        });
      } else if (job.tabId === "report-to-article") {
        const [repDoc, loadedScript] = await Promise.all([
          parseCandidateDocx(job.baseDocxFile!),
          resolveScriptDocForJob(),
        ]);
        primaryInputName = stripFileExt(job.baseDocxFile!.fileName);
        log("info", `已解析报道中英稿 ${job.baseDocxFile!.fileName}（${repDoc.rows.length} 行）`);

        job.stageCurrent = 2;
        job.stageLabel = "正在拉取报道引用的单篇文档...";
        notifyStateChanged();
        await preloadArticlesForJob(
          jobCatalog,
          effectiveLang,
          repDoc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
          repDoc.rows,
          log,
          signal,
        );

        job.stageCurrent = 3;
        job.stageLabel = "正在生成报道转文三语排版与批注...";
        notifyStateChanged();
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(repDoc.rows),
          jobCatalog,
          rule,
          aiOpts,
        );
        result = runReportToArticle({
          reportKind: store.reportKind,
          langName: effectiveLang,
          rule,
          hostGender: store.reportHostGender,
          proxyVoiceMode: store.reportProxyMode,
          zhEnDocx: repDoc,
          scriptDoc: loadedScript.scriptDoc,
          companionSheets: loadedScript.allSheets,
          speakerPresets: store.speakerPresets,
          catalog: jobCatalog,
          specialProfiles: store.specialProfiles,
        });
      } else {
        // Tab 4: extract-scripture
        if (store.esMode === "fellowship_doc") {
          const docCand = job.baseDocxFile ?? job.oldDocxFile!;
          primaryInputName = stripFileExt(docCand.fileName);
          const baseDoc = await parseCandidateDocx(docCand);
          log("info", `已解析底稿 ${docCand.fileName}（${baseDoc.rows.length} 行）`);

          job.stageCurrent = 2;
          job.stageLabel = "正在拉取本篇引用的单篇神话/圣经...";
          notifyStateChanged();
          await preloadArticlesForJob(
            jobCatalog,
            effectiveLang,
            baseDoc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
            baseDoc.rows,
            log,
            signal,
          );

          // Note: Tab 4 always extracts complete original sentences (`fullSentenceOnly: true`) + red-strikethrough truncation comments!
          job.stageCurrent = 3;
          job.stageLabel =
            store.esPlacementMode === "comment_only"
              ? "正在提取完整原句并写入插入批注..."
              : "正在提取完整原句并写入第三列与截取批注...";
          notifyStateChanged();
          result = runExtractScriptureDoc({
            mode: "fellowship_doc",
            placementMode: store.esPlacementMode,
            langName: effectiveLang,
            rule,
            baseDocx: baseDoc,
            catalog: jobCatalog,
            specialProfiles: store.specialProfiles,
          });
        } else {
          const loadedYtb = await resolveScriptDocForJob();
          primaryInputName = stripFileExt(loadedYtb.fileName);

          job.stageCurrent = 2;
          job.stageLabel = "正在拉取 YTB 选段引用的单篇文档...";
          notifyStateChanged();
          await preloadArticlesForJob(
            jobCatalog,
            effectiveLang,
            loadedYtb.sheet.rows.flat(),
            [],
            log,
            signal,
          );

          job.stageCurrent = 3;
          job.stageLabel = "正在按完整原句提取并拼装 YTB 选段...";
          notifyStateChanged();
          result = runExtractScriptureYtb({
            mode: "ytb_excerpts",
            langName: effectiveLang,
            rule,
            grid: loadedYtb.sheet.rows,
            catalog: jobCatalog,
            specialProfiles: store.specialProfiles,
          });
        }
      }

      if (signal.aborted) throw new Error("任务已手动停止");

      // Sync newly verified AI excerpts back to shared catalog cache
      if (sharedCatalog && jobCatalog?.aiVerifiedExcerpts) {
        sharedCatalog.aiVerifiedExcerpts = sharedCatalog.aiVerifiedExcerpts ?? new Map();
        for (const [k, v] of jobCatalog.aiVerifiedExcerpts.entries()) {
          sharedCatalog.aiVerifiedExcerpts.set(k, v);
        }
      }

      // Stage 4: Self-check AI repair (except comment_only Tab 4 where Col 3 is intentionally empty) + Auto-write output files
      job.stageCurrent = 4;
      job.stageLabel = "正在执行标点自检与自动落盘保存...";
      notifyStateChanged();

      if (!(job.tabId === "extract-scripture" && store.esPlacementMode === "comment_only")) {
        await repairFlaggedRowsWithAi(result, rule, aiOpts);
      }
      if (signal.aborted) throw new Error("任务已手动停止");

      // Log warnings / missing rows summary into per-job log buffer so reviewer can filter "提醒" in 日志 modal
      for (const r of result.rows) {
        if (r.status === "missing") {
          log("warn", `第 ${r.rowIndex + 1} 行未命中：${r.note}`);
        } else if (r.comment) {
          log("warn", `第 ${r.rowIndex + 1} 行批注：${r.comment.replace(/\n+/g, " | ").slice(0, 180)}`);
        }
      }

      const safeStem = primaryInputName.replace(/[\\/:*?"<>|]/g, "_").replace(/_(?:已整理|对比稿|已提取)$/g, "");
      const customOutDir = (store.batchOutputDirs[job.tabId] || "").trim();
      const targetOutDir = customOutDir || joinLocalSubdir(job.primaryDir, "已整理_输出");

      if (result.sourceDocx) {
        const cleanDocxBytes = await exportWorkflowResultToDocx(result);
        const langSuffix =
          job.tabId === "trilingual-update"
            ? ""
            : safeStem.includes(effectiveLang)
              ? ""
              : `_${effectiveLang}`;
        const outFileName = `${safeStem}${langSuffix}_已整理.docx`;

        if (targetOutDir) {
          const savedMain = await hostBridge.writeLocalOutputFile(targetOutDir, outFileName, cleanDocxBytes);
          job.savedOutputPath = savedMain.savedPath;
          log("info", `✅ 已保存整理稿：${savedMain.savedPath}`);
        } else {
          downloadFallbackBytes(
            cleanDocxBytes,
            outFileName,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          );
          log("info", `✅ 已触发浏览器下载：${outFileName}`);
        }

        // Dual output for Tab 2 (Trilingual / Bilingual Update): ALSO generate Word Track Changes diff manuscript (_对比稿.docx)!
        if (job.tabId === "trilingual-update") {
          const diffBytes = await exportWorkflowTrackChangesDiffDocx(result);
          const diffFileName = `${safeStem}_对比稿.docx`;
          if (targetOutDir) {
            const savedDiff = await hostBridge.writeLocalOutputFile(targetOutDir, diffFileName, diffBytes);
            job.savedDiffPath = savedDiff.savedPath;
            log("info", `✅ 已同步生成 Word 修订对比稿：${savedDiff.savedPath}`);
          } else {
            downloadFallbackBytes(
              diffBytes,
              diffFileName,
              "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            );
            log("info", `✅ 已同步下载 Word 修订对比稿：${diffFileName}`);
          }
        }

        // Companion God's words trilingual passages export (_神话段落.docx) for 1. 剧转文 and 2. 三语/中英更新 ONLY (not 3. 报道转文)
        if (job.tabId === "script-to-article" || job.tabId === "trilingual-update") {
          const godWordsBytes = await exportGodWordsTrilingualDocx(result, jobCatalog);
          if (godWordsBytes) {
            const gwFileName = `${safeStem}${langSuffix}_神话段落.docx`;
            if (targetOutDir) {
              const savedGw = await hostBridge.writeLocalOutputFile(targetOutDir, gwFileName, godWordsBytes);
              job.savedGodWordsPath = savedGw.savedPath;
              log("info", `✅ 已同步导出对应神话三语段落稿：${savedGw.savedPath}`);
            } else {
              downloadFallbackBytes(
                godWordsBytes,
                gwFileName,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
              );
              log("info", `✅ 已同步下载对应神话三语段落稿：${gwFileName}`);
            }
          }
        }
      } else if (result.ytbRows) {
        const csvBytes = buildCsvBytes(result.ytbRows);
        const outCsvName = `${safeStem}_${effectiveLang}_已提取.csv`;
        if (targetOutDir) {
          const savedCsv = await hostBridge.writeLocalOutputFile(targetOutDir, outCsvName, csvBytes);
          job.savedOutputPath = savedCsv.savedPath;
          log("info", `✅ 已保存 YTB 提取表：${savedCsv.savedPath}`);
        } else {
          downloadFallbackBytes(csvBytes, outCsvName, "text/csv;charset=utf-8");
          log("info", `✅ 已下载 YTB 提取表：${outCsvName}`);
        }
      }

      job.elapsedMs = Date.now() - (job.startedAtMs ?? Date.now());
      job.stats = result.stats;
      job.status = "done";
      job.stageLabel = "已完成";
      log(
        "info",
        `🎉 处理完成！实际用时 ${formatDurationSec(job.elapsedMs)} · 共 ${result.stats.totalRows} 行 | 已匹配 ${result.stats.matchedCount} | 需核对 ${result.stats.warningCount + result.stats.missingCount} | 批注 ${result.stats.commentCount}`,
      );
      diagLog.info(
        "批量完成",
        `[${effectiveLang}] ${job.title} 完成（用时 ${formatDurationSec(job.elapsedMs)}）`,
      );
    } catch (err) {
      job.elapsedMs = Date.now() - (job.startedAtMs ?? Date.now());
      const msg = err instanceof Error ? err.message : String(err);
      if (signal.aborted || msg === "任务已手动停止") {
        job.status = "stopped";
        job.stageLabel = "已手动停止";
        log("warn", `⏹ 任务已手动停止（已耗时 ${formatDurationSec(job.elapsedMs)}）`);
      } else {
        job.status = "failed";
        job.errorMsg = msg;
        job.stageLabel = "执行出错";
        log("error", `❌ 任务执行失败：${msg}`);
        diagLog.error("批量任务失败", `${job.title}: ${msg}`);
      }
    } finally {
      job.abortController = undefined;
      notifyStateChanged();
      refreshLogDialogIfOpen();
    }
  };

  const recomputeQueuePositions = () => {
    let pos = 1;
    for (const t of [
      "script-to-article",
      "trilingual-update",
      "report-to-article",
      "extract-scripture",
    ] as BatchWorkflowTabId[]) {
      for (const j of store.batchJobsByTab[t]) {
        if (j.status === "queued") {
          j.queuePosition = pos++;
        } else {
          j.queuePosition = undefined;
        }
      }
    }
  };

  const pumpBatchScheduler = () => {
    recomputeQueuePositions();
    const allQueued: BatchQueueJob[] = [];
    // Prioritize current active tab first, then background tabs
    const tabOrder: BatchWorkflowTabId[] = [
      tabId,
      ...([
        "script-to-article",
        "trilingual-update",
        "report-to-article",
        "extract-scripture",
      ] as BatchWorkflowTabId[]).filter((x) => x !== tabId),
    ];
    for (const t of tabOrder) {
      for (const j of store.batchJobsByTab[t]) {
        if (j.status === "queued") allQueued.push(j);
      }
    }

    while (activeRunningCount < store.batchConcurrency && allQueued.length > 0) {
      const nextJob = allQueued.shift()!;
      activeRunningCount += 1;
      recomputeQueuePositions();
      ensureLiveTickTimer();
      void executeSingleBatchJob(nextJob).finally(() => {
        activeRunningCount = Math.max(0, activeRunningCount - 1);
        pumpBatchScheduler();
      });
    }
    notifyStateChanged();
  };

  const enqueueJobsToRun = (targets: BatchQueueJob[]) => {
    let queuedAny = false;
    for (const job of targets) {
      if (job.status === "running" || job.status === "queued") continue;
      const missing = checkJobMissingRequirement(job);
      if (missing) {
        job.status = "failed";
        job.errorMsg = missing;
        appendJobLog(job, "error", `无法启动：${missing}`);
        continue;
      }
      job.status = "queued";
      job.errorMsg = undefined;
      job.abortController = new AbortController();
      queuedAny = true;
    }
    if (queuedAny) {
      pumpBatchScheduler();
    } else {
      notifyStateChanged();
    }
  };

  const stopJob = (job: BatchQueueJob) => {
    if (job.status === "queued") {
      job.status = "stopped";
      job.queuePosition = undefined;
      job.stageLabel = "已取消排队";
      appendJobLog(job, "warn", "⏹ 已取消排队");
      recomputeQueuePositions();
      notifyStateChanged();
      return;
    }
    if (job.status === "running" && job.abortController) {
      job.stageLabel = "正在停止...";
      job.abortController.abort();
      notifyStateChanged();
    }
  };

  const ingestCandidateFiles = (incoming: RawBatchCandidateFile[]) => {
    if (incoming.length === 0) return;

    // 1. First try attaching incoming missing partner files onto existing unpaired jobs in `jobs`!
    const remaining: RawBatchCandidateFile[] = [];
    for (const cand of incoming) {
      const analyzed = analyzeCandidateFile(cand);
      let attached = false;

      if (tabId === "script-to-article" || tabId === "report-to-article") {
        if (cand.ext === ".xlsx" || cand.ext === ".csv") {
          const waitingDocJob = jobs.find((j) => !j.scriptFile && j.baseDocxFile && j.status !== "running");
          const exactDocJob = jobs.find((j) => {
            if (j.scriptFile || !j.baseDocxFile || j.status === "running") return false;
            const bm = extractCorePairingMeta(j.baseDocxFile.fileName);
            return Boolean(bm.coreKey && analyzed.coreKey && (bm.coreKey === analyzed.coreKey || bm.coreKey.includes(analyzed.coreKey) || analyzed.coreKey.includes(bm.coreKey)));
          });
          const targetJ = exactDocJob ?? (incoming.length === 1 ? waitingDocJob : undefined);
          if (targetJ) {
            targetJ.scriptFile = cand;
            if (analyzed.detectedLangName) targetJ.langName = analyzed.detectedLangName;
            if (targetJ.status === "failed") {
              targetJ.status = "pending";
              targetJ.errorMsg = undefined;
            }
            appendJobLog(targetJ, "info", `已自动配对剧本表格：${cand.fileName}`);
            attached = true;
          }
        } else if (cand.ext === ".docx") {
          const exactScriptJob = jobs.find((j) => {
            if (j.baseDocxFile || !j.scriptFile || j.status === "running") return false;
            const sm = extractCorePairingMeta(j.scriptFile.fileName);
            return Boolean(sm.coreKey && analyzed.coreKey && (sm.coreKey === analyzed.coreKey || sm.coreKey.includes(analyzed.coreKey) || analyzed.coreKey.includes(sm.coreKey)));
          });
          const singleWaitJob = incoming.length === 1 ? jobs.find((j) => !j.baseDocxFile && j.scriptFile && j.status !== "running") : undefined;
          const targetJ = exactScriptJob ?? singleWaitJob;
          if (targetJ) {
            targetJ.baseDocxFile = cand;
            if (targetJ.status === "failed") {
              targetJ.status = "pending";
              targetJ.errorMsg = undefined;
            }
            appendJobLog(targetJ, "info", `已自动配对中英底稿：${cand.fileName}`);
            attached = true;
          }
        }
      } else if (tabId === "trilingual-update") {
        if (cand.ext === ".xlsx" || cand.ext === ".csv") {
          const exactTuJob = jobs.find((j) => {
            if (j.scriptFile || j.status === "running") return false;
            const refF = j.oldDocxFile ?? j.baseDocxFile;
            if (!refF) return false;
            const rm = extractCorePairingMeta(refF.fileName);
            return Boolean(rm.coreKey && analyzed.coreKey && (rm.coreKey === analyzed.coreKey || rm.coreKey.includes(analyzed.coreKey) || analyzed.coreKey.includes(rm.coreKey)));
          });
          if (exactTuJob) {
            exactTuJob.scriptFile = cand;
            if (exactTuJob.status === "failed") {
              exactTuJob.status = "pending";
              exactTuJob.errorMsg = undefined;
            }
            appendJobLog(exactTuJob, "info", `已自动配对新版剧本：${cand.fileName}`);
            attached = true;
          }
        } else if (cand.ext === ".docx" && analyzed.docxRole === "zh_en_base") {
          const exactOldJob = jobs.find((j) => {
            if (j.baseDocxFile || !j.oldDocxFile || j.status === "running") return false;
            const om = extractCorePairingMeta(j.oldDocxFile.fileName);
            return Boolean(om.coreKey && analyzed.coreKey && om.coreKey === analyzed.coreKey);
          });
          if (exactOldJob) {
            exactOldJob.baseDocxFile = cand;
            appendJobLog(exactOldJob, "info", `已自动配对中英底稿：${cand.fileName}`);
            attached = true;
          }
        }
      }

      if (!attached) remaining.push(cand);
    }

    // 2. Pair remaining files into new batch job rows
    if (remaining.length > 0) {
      const drafts = buildPairedBatchJobs(remaining, {
        workflowId: tabId,
        tuColumnScope: store.tuColumnScope,
        tuMode: store.tuMode,
        esMode: store.esMode,
      });

      const isTuTwoCol =
        tabId === "trilingual-update" &&
        (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");

      for (const draft of drafts) {
        const lang = isTuTwoCol ? "英文" : draft.detectedLangName || store.targetLanguage;
        const newJob: BatchQueueJob = {
          id: nextJobId(),
          tabId,
          selected: true,
          title: draft.title,
          langName: lang,
          primaryDir: draft.primaryDir,
          baseDocxFile: draft.baseDocxFile,
          oldDocxFile: draft.oldDocxFile,
          scriptFile: draft.scriptFile,
          status: "pending",
          stageCurrent: 0,
          stageTotal: 4,
          stageLabel: "就绪",
          elapsedMs: 0,
          logs: [
            {
              ts: nowHms(),
              level: "info",
              message: `已加入批量队列：${[
                draft.oldDocxFile?.fileName,
                draft.baseDocxFile?.fileName,
                draft.scriptFile?.fileName,
              ]
                .filter(Boolean)
                .join(" + ")}`,
            },
          ],
        };
        jobs.push(newJob);
      }
    }

    notifyStateChanged();
  };

  const pickSlotFileForJob = async (job: BatchQueueJob, slot: "baseDocx" | "oldDocx" | "script") => {
    const wantExts = slot === "script" ? ["xlsx", "csv"] : ["docx"];
    try {
      const paths = await hostBridge.pickLocalFiles({
        title: slot === "script" ? "选择配对的剧本/选段表格 (.xlsx/.csv)" : "选择配对的 Word 稿件 (.docx)",
        defaultDir: job.primaryDir && job.primaryDir !== "浏览器导入" ? job.primaryDir : undefined,
        extensions: wantExts,
      });
      if (!paths || paths.length === 0) return;
      const scanned = await hostBridge.scanLocalBatchPaths([paths[0]], wantExts.map((e) => `.${e}`), false);
      const item = scanned.files[0];
      if (!item) return;
      const cand: RawBatchCandidateFile = {
        id: nextCandidateId(),
        fileName: item.fileName,
        filePath: item.filePath,
        parentDir: item.parentDir,
        ext: item.ext.toLowerCase() as ".docx" | ".xlsx" | ".csv",
      };
      if (slot === "baseDocx") job.baseDocxFile = cand;
      else if (slot === "oldDocx") job.oldDocxFile = cand;
      else {
        job.scriptFile = cand;
        const det = detectLanguageFromFileName(cand.fileName);
        if (det && !(tabId === "trilingual-update" && (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only"))) {
          job.langName = det;
        }
      }
      if (!job.primaryDir || job.primaryDir === "浏览器导入") job.primaryDir = item.parentDir;
      if (job.status === "failed") {
        job.status = "pending";
        job.errorMsg = undefined;
      }
      appendJobLog(job, "info", `已手动指定文件：${cand.fileName}`);
      notifyStateChanged();
    } catch {
      // Browser fallback file input
      const inp = document.createElement("input");
      inp.type = "file";
      inp.accept = slot === "script" ? ".xlsx,.csv" : ".docx";
      inp.onchange = () => {
        const f = inp.files?.[0];
        if (!f) return;
        const mExt = /\.(docx|xlsx|csv)$/i.exec(f.name);
        const ext = (mExt ? `.${mExt[1].toLowerCase()}` : slot === "script" ? ".xlsx" : ".docx") as
          | ".docx"
          | ".xlsx"
          | ".csv";
        const cand: RawBatchCandidateFile = {
          id: nextCandidateId(),
          fileName: f.name,
          parentDir: hostBridge.getDroppedFilePath(f)?.replace(/[\\/][^\\/]+$/, "") || job.primaryDir || "浏览器导入",
          filePath: hostBridge.getDroppedFilePath(f) || undefined,
          ext,
          browserFile: f,
        };
        if (slot === "baseDocx") job.baseDocxFile = cand;
        else if (slot === "oldDocx") job.oldDocxFile = cand;
        else job.scriptFile = cand;
        if (job.status === "failed") {
          job.status = "pending";
          job.errorMsg = undefined;
        }
        appendJobLog(job, "info", `已手动指定文件：${cand.fileName}`);
        notifyStateChanged();
      };
      inp.click();
    };
  };

  // Render full batch workspace UI
  const allLangs = getAllLanguageNames();
  const isTuTwoCol =
    tabId === "trilingual-update" &&
    (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");
  const curOutDir = store.batchOutputDirs[tabId] || "";

  const totalCount = jobs.length;
  const selectedJobs = jobs.filter((j) => j.selected);
  const doneCount = jobs.filter((j) => j.status === "done").length;
  const runningCount = jobs.filter((j) => j.status === "running").length;
  const queuedCount = jobs.filter((j) => j.status === "queued").length;
  const stoppedCount = jobs.filter((j) => j.status === "stopped").length;
  const failedCount = jobs.filter((j) => j.status === "failed").length;
  const retryableJobs = jobs.filter((j) => j.status === "failed" || j.status === "stopped");
  const runnableAllJobs = jobs.filter((j) => j.status !== "running" && j.status !== "queued");
  const allChecked = totalCount > 0 && selectedJobs.length === totalCount;

  const renderTabSpecificConfigRows = (): string => {
    if (tabId === "script-to-article") {
      return `
        <div class="batch-config-row">
          <label class="checkbox-row" style="font-size:var(--text-xs);">
            <input type="checkbox" id="chk-s2a-drop-en" ${store.s2aDropEnglishColumn ? "checked" : ""} />
            <span>导出时删除中间英文列（如韩语双列成稿）</span>
          </label>
          <span class="field-hint">配对规则：拖入包含「中英底稿 .docx」与「剧本表格 .xlsx/.csv」的文件夹，系统自动按同名/同篇号配对成一条任务（也可单条手动补选）。</span>
        </div>
      `;
    }
    if (tabId === "trilingual-update") {
      return `
        <div class="batch-config-row">
          <div class="batch-inline-field">
            <span class="batch-inline-label">更新列范围</span>
            <div class="segmented-group" role="group" aria-label="更新列范围">
              <button type="button" class="seg-option" data-tu-scope="zh_en_target" aria-pressed="${store.tuColumnScope === "zh_en_target"}">三语全更（中+英+外）</button>
              <button type="button" class="seg-option" data-tu-scope="target_only" aria-pressed="${store.tuColumnScope === "target_only"}">只更外文（锁中英）</button>
              <button type="button" class="seg-option" data-tu-scope="zh_en" aria-pressed="${store.tuColumnScope === "zh_en"}">中英双列全更</button>
              <button type="button" class="seg-option" data-tu-scope="en_only" aria-pressed="${store.tuColumnScope === "en_only"}">中英只更英文</button>
            </div>
          </div>
          <div class="batch-inline-field">
            <span class="batch-inline-label">更新内容</span>
            <div class="segmented-group" role="group" aria-label="更新内容模式">
              <button type="button" class="seg-option" data-tu-mode="scripture_only" aria-pressed="${store.tuMode === "scripture_only"}">只更神话和摘自</button>
              <button type="button" class="seg-option" data-tu-mode="dialogue_and_scripture" aria-pressed="${store.tuMode === "dialogue_and_scripture"}">完整更台词+神话+摘自</button>
            </div>
          </div>
          <label class="checkbox-row" style="font-size:var(--text-xs);font-weight:600;color:var(--text-primary);">
            <input type="checkbox" id="chk-tu-update-bible" ${store.tuUpdateBible ? "checked" : ""} />
            <span>同时更新圣经章节（默认不勾，台前稿保持原圣经不变）</span>
          </label>
        </div>
        <div class="batch-config-row">
          <div class="batch-inline-field" style="flex:1;min-inline-size:280px;">
            <span class="batch-inline-label">英文《话在肉身显现》HTML库</span>
            <input
              type="text"
              id="inp-batch-en-html-dir"
              class="text-input mono-input"
              style="padding:0.32rem 0.55rem;font-size:var(--text-xs);"
              placeholder="选择本地《话在肉身显现》最新稿 HTML 文件夹（更新英文/中英列必选，自动去 (s)/(pl)）..."
              value="${esc(store.localEnHtmlDir)}"
            />
            <button type="button" id="btn-batch-pick-en-html" class="btn btn-compact">${icons.folderOpen} 选择HTML库</button>
          </div>
          <span class="field-hint">每篇完成后自动输出 <strong>2 份文件</strong>：<code>_已整理.docx</code> 与带 Word 修订痕迹的 <code>_对比稿.docx</code>。</span>
        </div>
      `;
    }
    if (tabId === "report-to-article") {
      return `
        <div class="batch-config-row">
          <div class="batch-inline-field">
            <span class="batch-inline-label">报道类型</span>
            <div class="segmented-group" role="group" aria-label="报道类型">
              <button type="button" class="seg-option" data-rep-kind="interview" aria-pressed="${store.reportKind === "interview"}">1. 专访</button>
              <button type="button" class="seg-option" data-rep-kind="church_life" aria-pressed="${store.reportKind === "church_life"}">2. 教会生活</button>
              <button type="button" class="seg-option" data-rep-kind="persecution" aria-pressed="${store.reportKind === "persecution"}">3. 迫害报道</button>
            </div>
          </div>
          <div class="batch-inline-field">
            <span class="batch-inline-label">主播性别</span>
            <div class="segmented-group" role="group" aria-label="主播性别">
              <button type="button" class="seg-option" data-rep-gender="auto" aria-pressed="${store.reportHostGender === "auto"}">自动识别</button>
              <button type="button" class="seg-option" data-rep-gender="female" aria-pressed="${store.reportHostGender === "female"}">女主播</button>
              <button type="button" class="seg-option" data-rep-gender="male" aria-pressed="${store.reportHostGender === "male"}">男主播</button>
            </div>
          </div>
          <div class="batch-inline-field">
            <span class="batch-inline-label">安全代讲声明</span>
            <select id="sel-rep-proxy" class="select-input" style="inline-size:auto;padding:0.3rem 0.55rem;font-size:var(--text-xs);">
              <option value="none" ${store.reportProxyMode === "none" ? "selected" : ""}>不替换代讲声明</option>
              <option value="female" ${store.reportProxyMode === "female" ? "selected" : ""}>女声代讲声明</option>
              <option value="male" ${store.reportProxyMode === "male" ? "selected" : ""}>男声代讲声明</option>
              <option value="plural" ${store.reportProxyMode === "plural" ? "selected" : ""}>多人代讲声明</option>
            </select>
          </div>
        </div>
      `;
    }
    // Tab 4: extract-scripture
    return `
      <div class="batch-config-row">
        <div class="batch-inline-field">
          <span class="batch-inline-label">源稿类型</span>
          <div class="segmented-group" role="group" aria-label="摘神话源稿类型">
            <button type="button" class="seg-option" data-es-mode="fellowship_doc" aria-pressed="${store.esMode === "fellowship_doc"}">交通 / 报道 Word (.docx)</button>
            <button type="button" class="seg-option" data-es-mode="ytb_excerpts" aria-pressed="${store.esMode === "ytb_excerpts"}">YTB 神话选段表 (.xlsx/.csv)</button>
          </div>
        </div>
        ${
          store.esMode === "fellowship_doc"
            ? `
              <div class="batch-inline-field">
                <span class="batch-inline-label">摘出内容放置位置</span>
                <div class="segmented-group" role="group" aria-label="摘出内容放置位置">
                  <button type="button" class="seg-option" data-es-place="column3" aria-pressed="${store.esPlacementMode === "column3"}">选项 1：把内容放到第三列（附截取/无需截取批注）</button>
                  <button type="button" class="seg-option" data-es-place="comment_only" aria-pressed="${store.esPlacementMode === "comment_only"}">选项 2：把内容放到插入批注（第三列留空）</button>
                </div>
              </div>
            `
            : `<span class="field-hint">YTB 模式自动提取单篇完整原句，按目标语种标点拼装说话人前缀与独立行摘自。</span>`
        }
      </div>
    `;
  };

  const renderJobSlotPills = (job: BatchQueueJob): string => {
    const pills: string[] = [];
    if (tabId === "script-to-article" || tabId === "report-to-article") {
      if (job.baseDocxFile) {
        pills.push(
          `<span class="batch-slot-pill" title="${esc(job.baseDocxFile.fileName)}"><span>底稿:</span><span class="batch-slot-name">${esc(job.baseDocxFile.fileName)}</span><button type="button" class="batch-slot-btn" data-pick-slot="baseDocx" data-job-id="${job.id}">更换</button></span>`,
        );
      } else {
        pills.push(
          `<span class="batch-slot-pill is-missing"><span>缺中英底稿</span><button type="button" class="batch-slot-btn" data-pick-slot="baseDocx" data-job-id="${job.id}">点击补选 .docx</button></span>`,
        );
      }
      if (job.scriptFile) {
        pills.push(
          `<span class="batch-slot-pill" title="${esc(job.scriptFile.fileName)}"><span>剧本:</span><span class="batch-slot-name">${esc(job.scriptFile.fileName)}</span><button type="button" class="batch-slot-btn" data-pick-slot="script" data-job-id="${job.id}">更换</button></span>`,
        );
      } else if (job.onlineScriptUrl) {
        pills.push(`<span class="batch-slot-pill"><span>在线剧本表格</span></span>`);
      } else {
        pills.push(
          `<span class="batch-slot-pill is-missing"><span>缺剧本表格</span><button type="button" class="batch-slot-btn" data-pick-slot="script" data-job-id="${job.id}">点击补选 .xlsx/.csv</button></span>`,
        );
      }
    } else if (tabId === "trilingual-update") {
      const mainDoc = job.oldDocxFile ?? job.baseDocxFile;
      if (mainDoc) {
        pills.push(
          `<span class="batch-slot-pill" title="${esc(mainDoc.fileName)}"><span>旧稿:</span><span class="batch-slot-name">${esc(mainDoc.fileName)}</span><button type="button" class="batch-slot-btn" data-pick-slot="oldDocx" data-job-id="${job.id}">更换</button></span>`,
        );
      } else {
        pills.push(
          `<span class="batch-slot-pill is-missing"><span>缺旧稿</span><button type="button" class="batch-slot-btn" data-pick-slot="oldDocx" data-job-id="${job.id}">补选 .docx</button></span>`,
        );
      }
      if (!isTuTwoCol) {
        if (job.oldDocxFile && job.baseDocxFile) {
          pills.push(
            `<span class="batch-slot-pill" title="${esc(job.baseDocxFile.fileName)}"><span>中英底稿:</span><span class="batch-slot-name">${esc(job.baseDocxFile.fileName)}</span><button type="button" class="batch-slot-btn" data-pick-slot="baseDocx" data-job-id="${job.id}">更换</button></span>`,
          );
        } else {
          pills.push(
            `<span class="batch-slot-pill"><span>中英底稿: 同旧稿</span><button type="button" class="batch-slot-btn" data-pick-slot="baseDocx" data-job-id="${job.id}">指定底稿</button></span>`,
          );
        }
      }
      if (store.tuMode === "dialogue_and_scripture") {
        if (job.scriptFile) {
          pills.push(
            `<span class="batch-slot-pill" title="${esc(job.scriptFile.fileName)}"><span>新剧本:</span><span class="batch-slot-name">${esc(job.scriptFile.fileName)}</span><button type="button" class="batch-slot-btn" data-pick-slot="script" data-job-id="${job.id}">更换</button></span>`,
          );
        } else {
          pills.push(
            `<span class="batch-slot-pill is-missing"><span>缺新版剧本</span><button type="button" class="batch-slot-btn" data-pick-slot="script" data-job-id="${job.id}">点击补选 .xlsx/.csv</button></span>`,
          );
        }
      }
    } else {
      // Tab 4
      if (store.esMode === "ytb_excerpts") {
        const sf = job.scriptFile;
        pills.push(
          sf
            ? `<span class="batch-slot-pill" title="${esc(sf.fileName)}"><span>选段表:</span><span class="batch-slot-name">${esc(sf.fileName)}</span></span>`
            : `<span class="batch-slot-pill is-missing"><span>缺选段表</span><button type="button" class="batch-slot-btn" data-pick-slot="script" data-job-id="${job.id}">补选</button></span>`,
        );
      } else {
        const df = job.baseDocxFile ?? job.oldDocxFile;
        pills.push(
          df
            ? `<span class="batch-slot-pill" title="${esc(df.fileName)}"><span>源稿:</span><span class="batch-slot-name">${esc(df.fileName)}</span></span>`
            : `<span class="batch-slot-pill is-missing"><span>缺源稿</span><button type="button" class="batch-slot-btn" data-pick-slot="baseDocx" data-job-id="${job.id}">补选</button></span>`,
        );
      }
    }
    return `<div class="batch-slot-list">${pills.join("")}</div>`;
  };

  const renderStatusCell = (job: BatchQueueJob): string => {
    const missing = checkJobMissingRequirement(job);
    if (job.status === "running") {
      const elap = job.startedAtMs ? Date.now() - job.startedAtMs : 0;
      const pct = Math.max(8, Math.min(96, Math.round((job.stageCurrent / Math.max(1, job.stageTotal)) * 100)));
      return `
        <div class="batch-status-line" style="color:var(--accent);">
          <span class="js-live-elapsed">处理中 (${job.stageCurrent}/${job.stageTotal}) · ${formatDurationSec(elap)}</span>
        </div>
        <div class="batch-mini-track"><div class="batch-mini-fill js-live-fill" style="inline-size:${pct}%"></div></div>
        <div class="batch-sub-detail js-live-stage" title="${esc(job.stageLabel)}">${esc(job.stageLabel)}</div>
      `;
    }
    if (job.status === "queued") {
      return `
        <div class="batch-status-line" style="color:var(--text-secondary);">
          <span>排队中${job.queuePosition ? ` (#${job.queuePosition})` : ""}</span>
        </div>
        <div class="batch-sub-detail">等待空闲并发线程...</div>
      `;
    }
    if (job.status === "done") {
      const st = job.stats;
      const statStr = st
        ? `匹配 ${st.matchedCount} · 核对 ${st.warningCount + st.missingCount} · 批注 ${st.commentCount}`
        : "已导出";
      return `
        <div class="batch-status-line" style="color:var(--status-ok-fg);">
          <span>已完成 · 实际用时 ${formatDurationSec(job.elapsedMs)}</span>
        </div>
        <div class="batch-sub-detail" title="${esc(statStr)}">${esc(statStr)}</div>
      `;
    }
    if (job.status === "stopped") {
      return `
        <div class="batch-status-line" style="color:var(--status-warn-fg);">
          <span>已停止 · ${formatDurationSec(job.elapsedMs)}</span>
        </div>
        <div class="batch-sub-detail">可随时点击「开始」重新运行</div>
      `;
    }
    if (job.status === "failed") {
      return `
        <div class="batch-status-line" style="color:var(--status-err-fg);">
          <span>失败 · ${formatDurationSec(job.elapsedMs)}</span>
        </div>
        <div class="batch-sub-detail" style="color:var(--status-err-fg);" title="${esc(job.errorMsg || "")}">${esc(job.errorMsg || "请点「日志」查看详情")}</div>
      `;
    }
    // pending
    if (missing) {
      return `
        <div class="batch-status-line" style="color:var(--status-warn-fg);">
          <span>待补齐配对</span>
        </div>
        <div class="batch-sub-detail">${esc(missing)}</div>
      `;
    }
    return `
      <div class="batch-status-line" style="color:var(--text-secondary);">
        <span>等待中</span>
      </div>
      <div class="batch-sub-detail">已就绪</div>
    `;
  };

  container.innerHTML = `
    <div class="batch-workspace">
      <section class="batch-config-card" aria-label="运行参数配置">
        <div class="batch-config-row">
          <div class="batch-inline-field">
            <label class="batch-inline-label" for="sel-batch-default-lang">默认目标语种</label>
            <select id="sel-batch-default-lang" class="select-input" style="inline-size:auto;min-inline-size:132px;padding:0.32rem 0.6rem;font-size:var(--text-xs);" ${isTuTwoCol ? "disabled" : ""}>
              ${allLangs
                .map(
                  (ln) =>
                    `<option value="${esc(ln)}" ${(isTuTwoCol ? "英文" : store.targetLanguage) === ln ? "selected" : ""}>${esc(ln)}</option>`,
                )
                .join("")}
            </select>
          </div>

          <div class="batch-inline-field">
            <label class="batch-inline-label" for="sel-batch-concurrency">多线程并发</label>
            <select id="sel-batch-concurrency" class="select-input" style="inline-size:auto;padding:0.32rem 0.6rem;font-size:var(--text-xs);">
              ${[1, 2, 3, 5]
                .map(
                  (n) =>
                    `<option value="${n}" ${store.batchConcurrency === n ? "selected" : ""}>同时处理 ${n} 份</option>`,
                )
                .join("")}
            </select>
          </div>

          <div class="batch-inline-field" style="flex:1;min-inline-size:260px;">
            <span class="batch-inline-label">自动保存目录</span>
            <input
              type="text"
              id="inp-batch-outdir"
              class="text-input mono-input"
              style="padding:0.32rem 0.55rem;font-size:var(--text-xs);"
              placeholder="默认自动保存在源稿同级「已整理_输出」子文件夹"
              value="${esc(curOutDir)}"
            />
            <button type="button" id="btn-batch-pick-outdir" class="btn btn-compact">${icons.folderOpen} 选择目录</button>
            ${curOutDir ? `<button type="button" id="btn-batch-reset-outdir" class="btn btn-compact">恢复默认</button>` : ""}
          </div>
        </div>
        ${renderTabSpecificConfigRows()}
      </section>

      <section id="batch-dropzone" class="batch-drop-bar" aria-label="批量文件与文件夹拖拽区">
        <div class="batch-drop-info">
          ${icons.upload}
          <div>
            <div class="batch-drop-title">将多个文件或整个文件夹拖入此处（自动按同名/同篇号配对任务，取消预览完成后直接自动保存）</div>
            <div class="batch-drop-sub">支持 <code>.docx</code> Word 稿件与 <code>.xlsx / .csv</code> 剧本或选段表混拖；也可点击右侧按钮批量选择文件或整个文件夹。</div>
          </div>
        </div>
        <div class="btn-row-compact">
          <button type="button" id="btn-batch-pick-files" class="btn">${icons.fileDoc} 选择多个文件</button>
          <button type="button" id="btn-batch-pick-folder" class="btn btn-primary">${icons.folderOpen} 选择整个文件夹</button>
          <input id="inp-batch-fallback-files" type="file" multiple accept=".docx,.xlsx,.csv" hidden />
        </div>
      </section>

      <section class="batch-queue-shell" aria-label="批量处理任务列表">
        <div class="batch-toolbar">
          <div class="batch-toolbar-left">
            <span class="batch-stat-chip">共 ${totalCount} 份</span>
            ${runningCount > 0 ? `<span class="batch-stat-chip" style="color:var(--accent);border-color:var(--accent);">处理中 ${runningCount}</span>` : ""}
            ${queuedCount > 0 ? `<span class="batch-stat-chip">排队 ${queuedCount}</span>` : ""}
            ${doneCount > 0 ? `<span class="batch-stat-chip" style="color:var(--status-ok-fg);">已完成 ${doneCount}</span>` : ""}
            ${stoppedCount > 0 ? `<span class="batch-stat-chip" style="color:var(--status-warn-fg);">已停止 ${stoppedCount}</span>` : ""}
            ${failedCount > 0 ? `<span class="batch-stat-chip" style="color:var(--status-err-fg);">失败 ${failedCount}</span>` : ""}
          </div>

          <div class="batch-toolbar-right">
            <button type="button" id="btn-batch-start-selected" class="btn btn-compact" ${selectedJobs.length === 0 ? "disabled" : ""}>
              ${icons.play} 开始勾选的 (${selectedJobs.length})
            </button>
            <button type="button" id="btn-batch-remove-selected" class="btn btn-compact" ${selectedJobs.length === 0 ? "disabled" : ""}>
              ${icons.trash} 移除勾选的
            </button>
            <button type="button" id="btn-batch-clear-all" class="btn btn-compact" ${totalCount === 0 ? "disabled" : ""}>
              清空列表
            </button>
            ${
              retryableJobs.length > 0
                ? `<button type="button" id="btn-batch-retry-failed" class="btn btn-compact">重试失败/已停止 (${retryableJobs.length})</button>`
                : ""
            }
            ${
              runningCount + queuedCount > 0
                ? `<button type="button" id="btn-batch-stop-all" class="btn btn-compact btn-danger">${icons.stop} 全部停止 (${runningCount + queuedCount})</button>`
                : ""
            }
            <button type="button" id="btn-batch-start-all" class="btn btn-primary btn-compact" ${runnableAllJobs.length === 0 ? "disabled" : ""}>
              ${icons.play} 全部开始 (${runnableAllJobs.length})
            </button>
          </div>
        </div>

        <div tabindex="0" role="region" aria-labelledby="batch-table-caption" class="table-wrapper batch-table-wrapper">
          <table class="batch-queue-table">
            <caption id="batch-table-caption">批量文稿处理队列</caption>
            <thead>
              <tr>
                <th style="inline-size:42px;text-align:center;">
                  <input type="checkbox" id="chk-batch-select-all" aria-label="全选所有任务" ${allChecked ? "checked" : ""} ${totalCount === 0 ? "disabled" : ""} />
                </th>
                <th>稿件与自动配对文件</th>
                <th style="inline-size:138px;">语言</th>
                <th style="inline-size:245px;">状态与耗时</th>
                <th style="inline-size:285px;">操作</th>
              </tr>
            </thead>
            <tbody>
              ${
                jobs.length === 0
                  ? `
                    <tr>
                      <td colspan="5" style="text-align:center;padding:3rem 1.5rem;color:var(--text-muted);">
                        暂无待处理稿件。请直接将多个文件或整个文件夹拖入上方虚线框，或点击「选择整个文件夹 / 选择多个文件」。
                      </td>
                    </tr>
                  `
                  : jobs
                      .map((job) => {
                        const isBusyJob = job.status === "running" || job.status === "queued";
                        const outFileNameOnly = job.savedOutputPath
                          ? job.savedOutputPath.split(/[\\/]/).pop() || job.savedOutputPath
                          : "";
                        const diffFileNameOnly = job.savedDiffPath
                          ? job.savedDiffPath.split(/[\\/]/).pop() || job.savedDiffPath
                          : "";
                        const gwFileNameOnly = job.savedGodWordsPath
                          ? job.savedGodWordsPath.split(/[\\/]/).pop() || job.savedGodWordsPath
                          : "";
                        return `
                          <tr class="${job.selected ? "is-selected" : ""}">
                            <td style="text-align:center;" data-label="选择">
                              <input type="checkbox" data-job-check="${job.id}" aria-label="勾选 ${esc(job.title)}" ${job.selected ? "checked" : ""} />
                            </td>
                            <th scope="row">
                              <div class="batch-job-title" title="${esc(job.title)}">${esc(job.title)}</div>
                              ${renderJobSlotPills(job)}
                              ${
                                outFileNameOnly
                                  ? `<div class="batch-output-hint" title="${esc(job.savedOutputPath || "")}">已保存: ${esc(outFileNameOnly)}${diffFileNameOnly ? ` + ${esc(diffFileNameOnly)}` : ""}${gwFileNameOnly ? ` + ${esc(gwFileNameOnly)}` : ""}</div>`
                                  : ""
                              }
                            </th>
                            <td data-label="语言">
                              <select
                                class="select-input"
                                data-job-lang="${job.id}"
                                style="padding:0.28rem 0.45rem;font-size:var(--text-xs);"
                                ${isBusyJob || isTuTwoCol ? "disabled" : ""}
                              >
                                ${allLangs
                                  .map(
                                    (ln) =>
                                      `<option value="${esc(ln)}" ${(isTuTwoCol ? "英文" : job.langName) === ln ? "selected" : ""}>${esc(ln)}</option>`,
                                  )
                                  .join("")}
                              </select>
                            </td>
                            <td class="batch-status-cell" data-label="状态" data-live-status-job="${job.id}">
                              ${renderStatusCell(job)}
                            </td>
                            <td data-label="操作">
                              <div class="batch-actions-cell">
                                ${
                                  isBusyJob
                                    ? `<button type="button" class="btn btn-xs btn-danger" data-job-stop="${job.id}">${icons.stop} 停止</button>`
                                    : `<button type="button" class="btn btn-xs btn-primary" data-job-start="${job.id}">${icons.play} ${job.status === "done" ? "重跑" : "开始"}</button>`
                                }
                                <button type="button" class="btn btn-xs" data-job-log="${job.id}">${icons.terminal} 日志</button>
                                ${
                                  job.savedOutputPath
                                    ? `<button type="button" class="btn btn-xs" data-job-open-file="${job.id}" title="直接用 Word/Excel 打开生成结果">打开文件</button>`
                                    : ""
                                }
                                ${
                                  job.savedDiffPath
                                    ? `<button type="button" class="btn btn-xs" data-job-open-diff="${job.id}" title="打开带修订痕迹的 Word 对比稿">对比稿</button>`
                                    : ""
                                }
                                ${
                                  job.savedGodWordsPath
                                    ? `<button type="button" class="btn btn-xs" data-job-open-gw="${job.id}" title="打开同步导出的对应神话三语段落对照稿">神话段落</button>`
                                    : ""
                                }
                                ${
                                  job.savedOutputPath
                                    ? `<button type="button" class="btn btn-xs" data-job-open-dir="${job.id}" title="在资源管理器中定位该输出文件">${icons.folderOpen} 文件夹</button>`
                                    : ""
                                }
                                ${
                                  !isBusyJob
                                    ? `<button type="button" class="btn btn-xs" data-job-remove="${job.id}" title="从列表移除">${icons.close}</button>`
                                    : ""
                                }
                              </div>
                            </td>
                          </tr>
                        `;
                      })
                      .join("")
              }
            </tbody>
          </table>
        </div>
      </section>
    </div>
  `;

  // Wire config controls
  container.querySelector<HTMLSelectElement>("#sel-batch-default-lang")?.addEventListener("change", (e) => {
    const nextLang = (e.target as HTMLSelectElement).value;
    store.targetLanguage = nextLang;
    if (resolvePunctuationRule(nextLang, store.customRules).langCode !== "en") {
      store.lastForeignLanguage = nextLang;
    }
    for (const j of jobs) {
      if (j.status === "pending") j.langName = nextLang;
    }
    savePrefsToStorage();
    notifyStateChanged();
  });

  container.querySelector<HTMLSelectElement>("#sel-batch-concurrency")?.addEventListener("change", (e) => {
    store.batchConcurrency = Math.max(1, Number((e.target as HTMLSelectElement).value) || 2);
    savePrefsToStorage();
    pumpBatchScheduler();
  });

  container.querySelector<HTMLInputElement>("#inp-batch-outdir")?.addEventListener("change", (e) => {
    store.batchOutputDirs[tabId] = (e.target as HTMLInputElement).value.trim();
    savePrefsToStorage();
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-pick-outdir")?.addEventListener("click", async () => {
    try {
      const picked = await hostBridge.pickLocalFolder({
        title: "选择批量自动导出保存文件夹",
        defaultDir: store.batchOutputDirs[tabId] || undefined,
      });
      if (!picked) return;
      store.batchOutputDirs[tabId] = picked;
      savePrefsToStorage();
      notifyStateChanged();
    } catch (err) {
      alert(err instanceof Error ? err.message : String(err));
    }
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-reset-outdir")?.addEventListener("click", () => {
    delete store.batchOutputDirs[tabId];
    savePrefsToStorage();
    notifyStateChanged();
  });

  // Tab-specific controls
  container.querySelector<HTMLInputElement>("#chk-s2a-drop-en")?.addEventListener("change", (e) => {
    store.s2aDropEnglishColumn = (e.target as HTMLInputElement).checked;
    notifyStateChanged();
  });

  container.querySelectorAll<HTMLButtonElement>("[data-tu-scope]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const scope = btn.dataset.tuScope as TrilingualUpdateColumnScope;
      store.tuColumnScope = scope;
      const twoCol = scope === "zh_en" || scope === "en_only";
      const curCode = resolvePunctuationRule(store.targetLanguage, store.customRules).langCode;
      if (twoCol && curCode !== "en") {
        store.lastForeignLanguage = store.targetLanguage;
        store.targetLanguage = "英文";
      } else if (!twoCol && curCode === "en" && store.lastForeignLanguage) {
        store.targetLanguage = store.lastForeignLanguage;
      }
      savePrefsToStorage();
      notifyStateChanged();
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-tu-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.tuMode = btn.dataset.tuMode as TrilingualUpdateMode;
      notifyStateChanged();
    });
  });

  container.querySelector<HTMLInputElement>("#chk-tu-update-bible")?.addEventListener("change", (e) => {
    store.tuUpdateBible = (e.target as HTMLInputElement).checked;
    savePrefsToStorage();
    notifyStateChanged();
  });

  container.querySelector<HTMLInputElement>("#inp-batch-en-html-dir")?.addEventListener("change", (e) => {
    store.localEnHtmlDir = (e.target as HTMLInputElement).value.trim();
    store.enHtmlCatalog = null;
    store.enHtmlLoadedDir = "";
    store.enHtmlArticleCount = 0;
    savePrefsToStorage();
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-pick-en-html")?.addEventListener("click", async () => {
    try {
      const picked = await hostBridge.pickLocalFolder({
        title: "选择本地英文《话在肉身显现》最新稿 HTML 文件夹",
        defaultDir: store.localEnHtmlDir || undefined,
      });
      if (!picked) return;
      store.localEnHtmlDir = picked;
      store.enHtmlCatalog = null;
      store.enHtmlLoadedDir = "";
      savePrefsToStorage();
      const payload = await hostBridge.loadLocalEnHtmlLibrary(picked);
      store.enHtmlCatalog = buildEnglishCatalogFromHtmlData(payload);
      store.enHtmlLoadedDir = picked;
      store.enHtmlArticleCount = payload.articles.length;
      diagLog.info("英文HTML库", `已索引 ${payload.fileNames.length} 个 HTML 文件（共 ${payload.articles.length} 篇）`);
      notifyStateChanged();
    } catch (err) {
      alert(err instanceof Error ? err.message : String(err));
    }
  });

  container.querySelectorAll<HTMLButtonElement>("[data-rep-kind]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.reportKind = btn.dataset.repKind as ReportKind;
      notifyStateChanged();
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-rep-gender]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.reportHostGender = btn.dataset.repGender as HostGender;
      notifyStateChanged();
    });
  });

  container.querySelector<HTMLSelectElement>("#sel-rep-proxy")?.addEventListener("change", (e) => {
    store.reportProxyMode = (e.target as HTMLSelectElement).value as ProxyVoiceMode;
    notifyStateChanged();
  });

  container.querySelectorAll<HTMLButtonElement>("[data-es-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.esMode = btn.dataset.esMode as ExtractScriptureMode;
      notifyStateChanged();
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-es-place]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.esPlacementMode = btn.dataset.esPlace as ExtractScripturePlacementMode;
      savePrefsToStorage();
      notifyStateChanged();
    });
  });

  // Drag & drop + File/Folder picker buttons
  const dropzone = container.querySelector<HTMLElement>("#batch-dropzone");
  dropzone?.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("is-dragover");
  });
  dropzone?.addEventListener("dragleave", () => {
    dropzone.classList.remove("is-dragover");
  });
  dropzone?.addEventListener("drop", async (e) => {
    e.preventDefault();
    dropzone.classList.remove("is-dragover");
    if (!e.dataTransfer) return;
    try {
      const cands = await extractDroppedBatchFiles(e.dataTransfer);
      ingestCandidateFiles(cands);
    } catch (err) {
      alert(err instanceof Error ? err.message : String(err));
    }
  });

  const allowedExtsForCurrentTab = (): string[] => {
    if (tabId === "extract-scripture") {
      return store.esMode === "ytb_excerpts" ? ["xlsx", "csv"] : ["docx"];
    }
    if (tabId === "trilingual-update" && store.tuMode === "scripture_only") {
      return ["docx"];
    }
    return ["docx", "xlsx", "csv"];
  };

  container.querySelector<HTMLButtonElement>("#btn-batch-pick-files")?.addEventListener("click", async () => {
    const exts = allowedExtsForCurrentTab();
    try {
      const paths = await hostBridge.pickLocalFiles({
        title: "选择待处理的文稿或剧本文件（可多选，同名自动配对）",
        extensions: exts,
      });
      if (!paths || paths.length === 0) return;
      const scanned = await hostBridge.scanLocalBatchPaths(
        paths,
        exts.map((e) => `.${e}`),
        true,
      );
      ingestCandidateFiles(
        scanned.files.map((sf) => ({
          id: nextCandidateId(),
          fileName: sf.fileName,
          filePath: sf.filePath,
          parentDir: sf.parentDir,
          ext: sf.ext.toLowerCase() as ".docx" | ".xlsx" | ".csv",
        })),
      );
    } catch {
      container.querySelector<HTMLInputElement>("#inp-batch-fallback-files")?.click();
    }
  });

  container.querySelector<HTMLInputElement>("#inp-batch-fallback-files")?.addEventListener("change", (e) => {
    const files = Array.from((e.target as HTMLInputElement).files || []);
    if (files.length === 0) return;
    const cands: RawBatchCandidateFile[] = files
      .filter((f) => ALLOWED_EXT_RE.test(f.name) && !f.name.startsWith("~$"))
      .map((f) => {
        const mExt = /\.(docx|xlsx|csv)$/i.exec(f.name);
        const ext = (mExt ? `.${mExt[1].toLowerCase()}` : ".docx") as ".docx" | ".xlsx" | ".csv";
        const p = hostBridge.getDroppedFilePath(f);
        return {
          id: nextCandidateId(),
          fileName: f.name,
          filePath: p || undefined,
          parentDir: p ? p.replace(/[\\/][^\\/]+$/, "") : "浏览器导入",
          ext,
          browserFile: f,
        };
      });
    ingestCandidateFiles(cands);
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-pick-folder")?.addEventListener("click", async () => {
    const exts = allowedExtsForCurrentTab();
    try {
      const folder = await hostBridge.pickLocalFolder({
        title: "选择包含待处理稿件/剧本的文件夹（自动扫描并同名配对）",
      });
      if (!folder) return;
      const scanned = await hostBridge.scanLocalBatchPaths(
        [folder],
        exts.map((e) => `.${e}`),
        true,
      );
      if (scanned.files.length === 0) {
        alert("所选文件夹内未找到可处理的文稿文件");
        return;
      }
      ingestCandidateFiles(
        scanned.files.map((sf) => ({
          id: nextCandidateId(),
          fileName: sf.fileName,
          filePath: sf.filePath,
          parentDir: sf.parentDir,
          ext: sf.ext.toLowerCase() as ".docx" | ".xlsx" | ".csv",
        })),
      );
    } catch (err) {
      alert(err instanceof Error ? err.message : String(err));
    }
  });

  // Batch toolbar actions
  container.querySelector<HTMLInputElement>("#chk-batch-select-all")?.addEventListener("change", (e) => {
    const checked = (e.target as HTMLInputElement).checked;
    for (const j of jobs) j.selected = checked;
    notifyStateChanged();
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-start-selected")?.addEventListener("click", () => {
    enqueueJobsToRun(jobs.filter((j) => j.selected));
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-start-all")?.addEventListener("click", () => {
    enqueueJobsToRun(jobs);
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-retry-failed")?.addEventListener("click", () => {
    enqueueJobsToRun(jobs.filter((j) => j.status === "failed" || j.status === "stopped"));
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-stop-all")?.addEventListener("click", () => {
    for (const j of jobs) {
      if (j.status === "queued" || j.status === "running") {
        stopJob(j);
      }
    }
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-remove-selected")?.addEventListener("click", () => {
    for (const j of jobs) {
      if (j.selected && (j.status === "queued" || j.status === "running")) {
        stopJob(j);
      }
    }
    store.batchJobsByTab[tabId] = jobs.filter((j) => !j.selected);
    notifyStateChanged();
  });

  container.querySelector<HTMLButtonElement>("#btn-batch-clear-all")?.addEventListener("click", () => {
    for (const j of jobs) {
      if (j.status === "queued" || j.status === "running") {
        stopJob(j);
      }
    }
    store.batchJobsByTab[tabId] = [];
    notifyStateChanged();
  });

  // Row-level controls
  container.querySelectorAll<HTMLInputElement>("[data-job-check]").forEach((chk) => {
    chk.addEventListener("change", () => {
      const job = jobs.find((j) => j.id === chk.dataset.jobCheck);
      if (job) {
        job.selected = chk.checked;
        notifyStateChanged();
      }
    });
  });

  container.querySelectorAll<HTMLSelectElement>("[data-job-lang]").forEach((sel) => {
    sel.addEventListener("change", () => {
      const job = jobs.find((j) => j.id === sel.dataset.jobLang);
      if (job) {
        job.langName = sel.value;
        appendJobLog(job, "info", `目标语言已切换为：${sel.value}`);
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-pick-slot]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobId);
      const slot = btn.dataset.pickSlot as "baseDocx" | "oldDocx" | "script";
      if (job && slot) {
        void pickSlotFileForJob(job, slot);
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-start]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobStart);
      if (job) enqueueJobsToRun([job]);
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-stop]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobStop);
      if (job) stopJob(job);
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-log]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobLog);
      if (job) openJobLogDialog(job);
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-open-file]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobOpenFile);
      if (!job?.savedOutputPath) return;
      try {
        await hostBridge.openLocalPath(job.savedOutputPath, false, { openFile: true });
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-open-diff]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobOpenDiff);
      if (!job?.savedDiffPath) return;
      try {
        await hostBridge.openLocalPath(job.savedDiffPath, false, { openFile: true });
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-open-gw]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobOpenGw);
      if (!job?.savedGodWordsPath) return;
      try {
        await hostBridge.openLocalPath(job.savedGodWordsPath, false, { openFile: true });
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-open-dir]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const job = jobs.find((j) => j.id === btn.dataset.jobOpenDir);
      if (!job?.savedOutputPath) return;
      try {
        await hostBridge.openLocalPath(job.savedOutputPath, false, { revealInFolder: true });
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-job-remove]").forEach((btn) => {
    btn.addEventListener("click", () => {
      store.batchJobsByTab[tabId] = jobs.filter((j) => j.id !== btn.dataset.jobRemove);
      notifyStateChanged();
    });
  });
}
