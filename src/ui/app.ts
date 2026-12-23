import {
  collectQuotedPassagesFromDocxRows,
  precomputeAiExcerptsIntoCatalog,
  repairFlaggedRowsWithAi,
} from "../ai/excerpt-extractor";
import { resolveDefaultHandoffPrefix } from "../catalog/handoff-presets";
import { stripLeadingHymnNumber } from "../catalog/citation-parsers";
import { CloudCatalogLoader } from "../catalog/cloud-loader";
import { BUILTIN_PUNCTUATION_RULES, resolvePunctuationRule } from "../catalog/lang-presets";
import {
  loadReportFilterMasterPresets,
  loadTaskMasterWorkbook,
} from "../catalog/master-tables-loader";
import { classifyDocxRow, type DocxTableRow, parseRichDocx } from "../docx/docx-model";
import {
  type ParsedSheetTab,
  gridToScriptDocument,
  readCsvGrid,
  readXlsxAllSheets,
} from "../docx/script-table-reader";
import { GoogleDocsClient } from "../google/docs-client";
import {
  deliverHandoffWorkbookToDriveFolder,
  exportGoogleSheetTemplateAsXlsx,
  fetchRichHandoffScriptFromGoogleSheet,
  parseGoogleDriveFolderId,
} from "../google/drive-handoff-client";
import { GoogleSheetsClient } from "../google/sheets-client";
import { parseGoogleResourceUrl } from "../google/url-parser";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import { findArticleInCatalog, normMatchKey } from "../engine/text-matcher";
import type { LanguageResourceLinks } from "../types/domain";
import type { PerLanguageSheetColumnConfig } from "../types/schema-config";
import { runExtractScriptureDoc, runExtractScriptureYtb } from "../workflows/extract-scripture";
import {
  type HandoffBatchRunResult,
  type HandoffGeneratedWorkbook,
  buildMergedHandoffWorkbookBytes,
  generateHandoffWorkbookForLanguage,
  scanSourceScriptForHandoff,
} from "../workflows/handoff-extract";
import { runReportToArticle } from "../workflows/report-to-article";
import { runScriptToArticle } from "../workflows/script-to-article";
import { computeStats, exportWorkflowResultToDocx } from "../workflows/shared-helpers";
import { runTrilingualUpdate } from "../workflows/trilingual-update";
import type { WorkflowRunResult } from "../workflows/types";
import {
  buildBuiltinFallbackHandoffTemplateXlsx,
  packMultipleFilesIntoZip,
  parseRichHandoffScriptXlsx,
} from "../xlsx/handoff-xlsx";
import { renderBatchWorkspace } from "./batch-workspace";
import { renderHandoffStage } from "./handoff-stage";
import { renderHeaderBar } from "./header-bar";
import { renderPartMergeWorkspace } from "./part-merge-view";
import { renderPreviewStage } from "./preview-stage";
import { openSettingsDialog } from "./settings-dialog";
import { renderSetupPanel } from "./setup-panels";
import {
  type BatchWorkflowTabId,
  type LoadedScriptSource,
  notifyStateChanged,
  savePrefsToStorage,
  store,
  subscribeState,
} from "./state";

const sheetsClient = new GoogleSheetsClient(() => hostBridge.getValidAccessToken());
const docsClient = new GoogleDocsClient(() => hostBridge.getValidAccessToken());
const catalogLoader = new CloudCatalogLoader(sheetsClient, docsClient);

function downloadBytes(bytes: Uint8Array, filename: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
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

async function parseUploadedScriptFile(file: File): Promise<{ sheets: ParsedSheetTab[] }> {
  if (file.name.toLowerCase().endsWith(".csv")) {
    const txt = await file.text();
    return { sheets: [{ name: file.name, rows: readCsvGrid(txt) }] };
  }
  const bytes = new Uint8Array(await file.arrayBuffer());
  const sheets = await readXlsxAllSheets(bytes);
  if (sheets.length === 0) throw new Error("该 Excel 文件没有可读取的工作表");
  return { sheets };
}

async function fetchGoogleSheetTabs(rawUrl: string): Promise<{ title: string; sheets: ParsedSheetTab[] }> {
  const parsed = parseGoogleResourceUrl(rawUrl, "sheet");
  if (!parsed || parsed.kind !== "sheet") {
    throw new Error("无效的 Google 表格链接或 ID");
  }
  if (store.auth.authorized) {
    const meta = await sheetsClient.getSpreadsheetMeta(parsed.id);
    if (meta.sheets.length === 0) throw new Error("表格内未找到工作表");
    if (parsed.gid !== null) {
      const only = meta.sheets.find((s) => s.sheetId === parsed.gid) ?? meta.sheets[0];
      const { grid } = await sheetsClient.fetchRichGrid(parsed.id, only.sheetId);
      return {
        title: meta.title || only.title,
        sheets: [{ name: only.title, rows: grid.map((row) => row.map((c) => c.text ?? "")) }],
      };
    }
    const fetchedTabs: ParsedSheetTab[] = [];
    for (const tab of meta.sheets) {
      const { grid } = await sheetsClient.fetchRichGrid(parsed.id, tab.sheetId);
      fetchedTabs.push({
        name: tab.title,
        rows: grid.map((row) => row.map((c) => c.text ?? "")),
      });
    }
    return { title: meta.title || fetchedTabs[0].name, sheets: fetchedTabs };
  }
  const xlsxBytes = await hostBridge.fetchPublicSheetXlsxBytes(parsed.id);
  const sheets = await readXlsxAllSheets(xlsxBytes);
  return { title: parsed.id, sheets };
}

function setScriptSource(
  target: "s2a" | "tu" | "report" | "ytb",
  fileName: string,
  sheets: ParsedSheetTab[],
  selectedSheetName?: string,
): void {
  const preferredDefault =
    sheets.find((s) => /书稿分行稿|分行稿|定稿|final/i.test(s.name))?.name || sheets[0]?.name || "";
  const sel = selectedSheetName || preferredDefault;
  const activeSheet = sheets.find((s) => s.name === sel) ?? sheets[0];
  if (!activeSheet) return;

  if (target === "ytb") {
    store.esYtbFileName = fileName;
    store.esYtbSheets = sheets;
    store.esYtbSelectedSheet = activeSheet.name;
  } else {
    const src: LoadedScriptSource = {
      fileName,
      sheets,
      selectedSheetName: activeSheet.name,
      scriptDoc: gridToScriptDocument(
        fileName,
        activeSheet.rows,
        sheets.map((s) => s.name),
        activeSheet.name,
      ),
    };
    if (target === "s2a") store.s2aScript = src;
    else if (target === "tu") store.tuNewScript = src;
    else store.reportScript = src;
  }
  diagLog.info("表格加载", `已加载 ${fileName} [${activeSheet.name}]，共 ${activeSheet.rows.length} 行`);
  notifyStateChanged();
}

function findByLangAliases<T>(map: Record<string, T> | undefined, rule: ReturnType<typeof resolvePunctuationRule>, rawLang: string): T | undefined {
  if (!map) return undefined;
  for (const key of [rule.langName, rawLang, ...rule.aliases]) {
    if (map[key]) return map[key];
  }
  return undefined;
}

function getMergedColsForLang(langName: string): Partial<PerLanguageSheetColumnConfig> | undefined {
  const rule = resolvePunctuationRule(langName, store.customRules);
  const cloudCols = findByLangAliases(store.cloudConfig?.colsByLang, rule, langName);
  const qOv = findByLangAliases(store.quickLangOverrides, rule, langName);
  const merged: Partial<PerLanguageSheetColumnConfig> = { ...(cloudCols ?? {}), ...(qOv?.cols ?? {}) };
  if (rule.langCode === "en" && merged.manuscriptTargetColIndex === undefined) {
    merged.manuscriptTargetColIndex = merged.manuscriptEnColIndex ?? 2;
  }
  return Object.keys(merged).length > 0 ? merged : undefined;
}

function setProgress(percent: number, label: string): void {
  store.progressPercent = Math.max(0, Math.min(100, Math.round(percent)));
  store.progressLabel = label;
  notifyStateChanged();
}

async function preloadMatchingArticlesIntoCatalog(
  hints: string[],
  onTick?: (done: number, total: number) => void,
  langOverride?: string,
): Promise<void> {
  const targetLang = langOverride || store.targetLanguage;
  const catalog = store.catalogsByLang[targetLang];
  if (!catalog) return;
  const langCols = getMergedColsForLang(targetLang);
  const urlsToFetch = new Set<string>();
  const unmatchedProbes = new Set<string>();
  const emptyLinkTitles = new Set<string>();

  for (const hint of hints) {
    if (!hint) continue;
    const bracketMatches = [...hint.matchAll(/《[^》]+》/g)].map((m) => m[0]);
    const probes = bracketMatches.length > 0 ? bracketMatches : hint.includes("《") ? [hint] : [];
    for (const p of probes) {
      const isExplicitWordCite = /话[・·]|神的交通/u.test(p);
      const entry = findArticleInCatalog(catalog.articles, p, p, p);
      if (!entry) {
        if (isExplicitWordCite) unmatchedProbes.add(p);
      } else {
        const candidateUrls = [
          ...(entry.docUrl ? [entry.docUrl] : []),
          ...(entry.childDocUrls ?? []),
        ];
        if (candidateUrls.length === 0) {
          emptyLinkTitles.add(entry.zhTitle || p);
        } else {
          if (entry.childDocUrls && entry.childDocUrls.length > 0) {
            diagLog.info(
              "分段汇总检索",
              `「${entry.zhTitle || p}」包含 ${entry.childDocUrls.length} 个下属选段文稿，已自动加入检索队列`,
            );
          }
          for (const u of candidateUrls) {
            if (!catalog.articleDocsCache.has(u)) urlsToFetch.add(u);
          }
        }
      }
    }
  }

  if (unmatchedProbes.size > 0) {
    diagLog.warn("单篇匹配", `未在《摘自汇总》目录匹配到篇目：${[...unmatchedProbes].slice(0, 4).join("、")}`);
  }
  if (emptyLinkTitles.size > 0) {
    diagLog.warn(
      "单篇链接缺失",
      `《摘自汇总》已找到篇目但单篇链接列为空：${[...emptyLinkTitles].slice(0, 4).join("、")}（请检查单篇链接列号配置）`,
    );
  }

  if (urlsToFetch.size === 0) {
    onTick?.(1, 1);
    return;
  }
  const urlList = [...urlsToFetch];
  const total = urlList.length;
  diagLog.info("单篇加载", `正在从云端实时拉取最新单篇/选段 .docx（共 ${total} 篇）...`);
  let okCount = 0;
  let finishedCount = 0;
  let nextIdx = 0;
  const CONCURRENCY = Math.min(4, total);

  const worker = async () => {
    while (nextIdx < urlList.length) {
      const idx = nextIdx++;
      const url = urlList[idx];
      try {
        let paras = await catalogLoader.loadArticleManuscript(url, langCols);
        if (paras.length === 0) {
          await new Promise((r) => setTimeout(r, 400));
          paras = await catalogLoader.loadArticleManuscript(url, langCols);
        }
        catalog.articleDocsCache.set(url, paras);
        if (paras.length > 0) okCount += 1;
      } catch (err) {
        try {
          await new Promise((r) => setTimeout(r, 600));
          const paras = await catalogLoader.loadArticleManuscript(url, langCols);
          catalog.articleDocsCache.set(url, paras);
          if (paras.length > 0) okCount += 1;
        } catch (retryErr) {
          diagLog.error(
            "单篇加载失败",
            `单篇读取失败: ${retryErr instanceof Error ? retryErr.message : String(err)}`,
          );
        }
      } finally {
        finishedCount += 1;
        onTick?.(finishedCount, total);
      }
    }
  };

  await Promise.all(Array.from({ length: CONCURRENCY }, () => worker()));
  diagLog.info("单篇加载", `单篇实时拉取完成：成功解析 ${okCount}/${total} 篇`);
}

async function preloadMatchingHymnsIntoCatalog(rows: DocxTableRow[]): Promise<void> {
  const catalog = store.catalogsByLang[store.targetLanguage];
  if (!catalog || catalog.hymns.length === 0) return;
  const langCols = getMergedColsForLang(store.targetLanguage);

  const hymnTitleRows = rows.filter((r) => classifyDocxRow(r) === "hymn_title");
  if (hymnTitleRows.length === 0 && !rows.some((r) => classifyDocxRow(r) === "hymn_lyrics")) return;

  const jobs: Array<Promise<void>> = [];
  let loadedAnyDirectHymn = false;

  for (const r of hymnTitleRows) {
    const cleanZh = normMatchKey(stripLeadingHymnNumber(r.cells[0]?.text ?? ""));
    const cleanEn = normMatchKey(stripLeadingHymnNumber(r.cells[1]?.text ?? ""));
    const hit = catalog.hymns.find(
      (h) =>
        (cleanZh && normMatchKey(stripLeadingHymnNumber(h.zhTitle)) === cleanZh) ||
        (cleanEn && normMatchKey(stripLeadingHymnNumber(h.enTitle)) === cleanEn),
    );
    if (hit?.docUrl && hit.lines.length === 0) {
      loadedAnyDirectHymn = true;
      jobs.push(
        catalogLoader
          .loadArticleManuscript(hit.docUrl, langCols)
          .then((paras) => {
            hit.lines = paras;
          })
          .catch((err) => {
            diagLog.warn("诗歌加载", `单首诗歌《${hit.zhTitle}》拉取失败: ${err instanceof Error ? err.message : String(err)}`);
          }),
      );
    }
  }

  if (jobs.length > 0) {
    diagLog.info("诗歌加载", `正在按歌名懒加载 ${jobs.length} 首云端诗歌正文...`);
    await Promise.all(jobs);
  }

  if (
    !loadedAnyDirectHymn &&
    catalog.hymnCollectionDocUrl &&
    !catalog.hymns.some((h) => h.lines.length > 0 && h.docUrl === catalog.hymnCollectionDocUrl)
  ) {
    try {
      const paras = await catalogLoader.loadArticleManuscript(catalog.hymnCollectionDocUrl, langCols);
      if (paras.length > 0) {
        catalog.hymns.push({
          zhTitle: "__collection__",
          enTitle: "__collection__",
          targetTitle: "",
          docUrl: catalog.hymnCollectionDocUrl,
          lines: paras,
        });
      }
    } catch (err) {
      diagLog.warn("诗歌定稿", `《教会诗歌》总定稿拉取失败: ${err instanceof Error ? err.message : String(err)}`);
    }
  }
}

async function fallbackSearchDriveForUncitedQuotes(rows: DocxTableRow[]): Promise<void> {
  const catalog = store.catalogsByLang[store.targetLanguage];
  if (!catalog || !store.auth.authorized) return;

  const probes: string[] = [];
  for (const row of rows) {
    const sem = classifyDocxRow(row);
    if (sem !== "god_words" && sem !== "mixed_god_words") continue;
    const zh = row.cells[0]?.text ?? "";
    const en = row.cells[1]?.text ?? "";
    if (/《话[・·]|the\s+word,\s*vol\./i.test(`${zh} ${en}`)) continue;
    const cleaned = zh
      .replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*[“"]?/, "")
      .replace(/[”"。！？!?]/g, "")
      .trim();
    if (cleaned.length >= 12) {
      probes.push(cleaned.slice(0, 22));
    }
    if (probes.length >= 3) break;
  }

  if (probes.length === 0) return;
  for (const probe of probes) {
    try {
      const files = await docsClient.searchDriveFilesByFullText(probe, 2);
      for (const f of files) {
        const fakeUrl = f.webViewLink || `https://docs.google.com/document/d/${f.id}/edit`;
        if (!catalog.articleDocsCache.has(fakeUrl)) {
          const paras = await docsClient.fetchArticleParagraphs(f.id);
          if (paras.length > 0) catalog.articleDocsCache.set(fakeUrl, paras);
        }
      }
    } catch {
      // non-fatal fallback search
    }
  }
}

export async function mountWorkbenchApp(root: HTMLElement): Promise<void> {
  hostBridge.initSessionToken();

  root.innerHTML = `
    <div class="app-shell">
      <div id="slot-header"></div>
      <div id="slot-update-banner"></div>
      <main class="workbench-tabpanel-host">
        <div id="workbench-grid" class="workbench-grid">
          <div id="slot-rail"></div>
          <div id="slot-stage"></div>
        </div>
        <div id="slot-batch" class="batch-full-host" hidden></div>
        <div id="slot-part-merge" class="part-merge-full-host" hidden></div>
      </main>
      <dialog id="settings-dialog" class="dialog-wide" aria-labelledby="dlg-settings-title" closedby="any"></dialog>
      <dialog id="pm-lang-dialog" class="dialog-wide" aria-labelledby="dlg-pm-lang-title" closedby="any"></dialog>
      <dialog id="job-log-dialog" class="dialog-wide" aria-labelledby="dlg-job-log-title" closedby="any"></dialog>
    </div>
  `;

  const slotHeader = root.querySelector<HTMLElement>("#slot-header")!;
  const slotUpdateBanner = root.querySelector<HTMLElement>("#slot-update-banner")!;
  const workbenchGrid = root.querySelector<HTMLElement>("#workbench-grid")!;
  const slotRail = root.querySelector<HTMLElement>("#slot-rail")!;
  const slotStage = root.querySelector<HTMLElement>("#slot-stage")!;
  const slotBatch = root.querySelector<HTMLElement>("#slot-batch")!;
  const slotPartMerge = root.querySelector<HTMLElement>("#slot-part-merge")!;
  const settingsDlg = root.querySelector<HTMLDialogElement>("#settings-dialog")!;
  const pmLangDlg = root.querySelector<HTMLDialogElement>("#pm-lang-dialog")!;
  const jobLogDlg = root.querySelector<HTMLDialogElement>("#job-log-dialog")!;

  settingsDlg.addEventListener("close", () => {
    settingsDlg.returnValue = "";
  });
  pmLangDlg.addEventListener("close", () => {
    pmLangDlg.returnValue = "";
  });
  jobLogDlg.addEventListener("close", () => {
    jobLogDlg.returnValue = "";
    store.activeLogDialogJobId = "";
  });

  if (!("closedBy" in HTMLDialogElement.prototype)) {
    const isOutsideDialog = (ev: PointerEvent, dlg: HTMLDialogElement) => {
      const rect = dlg.getBoundingClientRect();
      return (
        ev.clientX < rect.left ||
        ev.clientX > rect.right ||
        ev.clientY < rect.top ||
        ev.clientY > rect.bottom
      );
    };
    for (const targetDlg of [settingsDlg, pmLangDlg, jobLogDlg]) {
      let pressedOutside = false;
      targetDlg.addEventListener("pointerdown", (ev) => {
        if (ev.target === targetDlg) {
          pressedOutside = isOutsideDialog(ev, targetDlg);
        } else {
          pressedOutside = false;
        }
      });
      targetDlg.addEventListener("pointerup", (ev) => {
        if (pressedOutside && ev.target === targetDlg && isOutsideDialog(ev, targetDlg)) {
          targetDlg.close();
        }
        pressedOutside = false;
      });
    }
  }

  try {
    const [authStatus, geminiSummary] = await Promise.all([
      hostBridge.getAuthStatus(),
      hostBridge.getGeminiKeySummary(),
    ]);
    store.auth = authStatus;
    store.geminiSummary = geminiSummary;
  } catch {
    // non-fatal
  }

  const loadCloudConfig = async (url: string) => {
    try {
      store.busy = true;
      notifyStateChanged();
      store.cloudConfig = await catalogLoader.loadCloudWorkspaceConfig(url);
      if (store.cloudConfig.rules?.length) {
        store.customRules = store.cloudConfig.rules;
      }
      diagLog.info("云端配置", `总配置表加载完成，共 ${Object.keys(store.cloudConfig.linksByLang).length} 个语种`);

      const sh = store.cloudConfig.sharedSheets;
      if (sh.taskMasterUrl && sh.taskMasterUrl !== store.taskMasterUrl) {
        store.taskMasterUrl = sh.taskMasterUrl;
        savePrefsToStorage();
        const data = await loadTaskMasterWorkbook(sheetsClient, sh.taskMasterUrl);
        store.taskMasterLinks = data.linksByLangCode;
        if (data.specialProfiles.length > 0) store.specialProfiles = data.specialProfiles;
        diagLog.info("任务表格", `已随总表自动同步《任务表格》(${Object.keys(data.linksByLangCode).length} 语种)`);
      }
      if (sh.reportFilterMasterUrl && sh.reportFilterMasterUrl !== store.reportFilterMasterUrl) {
        store.reportFilterMasterUrl = sh.reportFilterMasterUrl;
        savePrefsToStorage();
        const presets = await loadReportFilterMasterPresets(sheetsClient, sh.reportFilterMasterUrl);
        if (presets.length > 0) store.speakerPresets = presets;
        diagLog.info("报道筛选总表", `已随总表自动同步 (${presets.length} 语种)`);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("云端配置", msg);
      alert(msg);
    } finally {
      store.busy = false;
      notifyStateChanged();
    }
  };

  const loadTaskMaster = async (url: string) => {
    try {
      store.busy = true;
      notifyStateChanged();
      const data = await loadTaskMasterWorkbook(sheetsClient, url);
      store.taskMasterLinks = data.linksByLangCode;
      if (data.specialProfiles.length > 0) {
        store.specialProfiles = data.specialProfiles;
      }
      savePrefsToStorage();
      diagLog.info(
        "任务表格",
        `已连接《任务表格》：${Object.keys(data.linksByLangCode).length} 个语种链接，${data.specialProfiles.length} 条特殊点`,
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("任务表格", msg);
      alert(msg);
    } finally {
      store.busy = false;
      notifyStateChanged();
    }
  };

  const loadReportMaster = async (url: string) => {
    try {
      store.busy = true;
      notifyStateChanged();
      const presets = await loadReportFilterMasterPresets(sheetsClient, url);
      if (presets.length > 0) {
        store.speakerPresets = presets;
        savePrefsToStorage();
      }
      diagLog.info("报道筛选总表", `已同步 ${presets.length} 个语种的主持人男女/导语/结语/代讲声明`);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("报道筛选总表", msg);
      alert(msg);
    } finally {
      store.busy = false;
      notifyStateChanged();
    }
  };

  const buildMergedLinksForLang = (langName: string): LanguageResourceLinks => {
    const rule = resolvePunctuationRule(langName, store.customRules);
    const taskEntry = store.taskMasterLinks[rule.langCode];
    const cloudLinks = findByLangAliases(store.cloudConfig?.linksByLang, rule, langName);
    const qOv = findByLangAliases(store.quickLangOverrides, rule, langName);

    return {
      langName: rule.langName,
      articleCatalogUrl:
        qOv?.articleCatalogUrl ||
        cloudLinks?.articleCatalogUrl ||
        taskEntry?.articleCatalogSpreadsheetUrl ||
        "",
      specialCitationsUrl: qOv?.specialCitationsUrl || cloudLinks?.specialCitationsUrl,
      bibleSheetUrl: qOv?.bibleSheetUrl || cloudLinks?.bibleSheetUrl || taskEntry?.bibleSheetUrl || "",
      wordHymnDirUrl: qOv?.wordHymnDirUrl || cloudLinks?.wordHymnDirUrl,
      churchHymnDirUrl: qOv?.churchHymnDirUrl || cloudLinks?.churchHymnDirUrl,
      idiomSheetUrl: qOv?.idiomSheetUrl || cloudLinks?.idiomSheetUrl || "",
      onlineBibleBackupUrl: qOv?.onlineBibleBackupUrl || cloudLinks?.onlineBibleBackupUrl,
      catholicBibleUrl: qOv?.catholicBibleUrl || cloudLinks?.catholicBibleUrl,
      digitsSheetUrl: qOv?.digitsSheetUrl || cloudLinks?.digitsSheetUrl,
      hymnSheetUrl: qOv?.hymnSheetUrl || cloudLinks?.hymnSheetUrl || "",
      extraCitationSheetUrl: cloudLinks?.extraCitationSheetUrl,
      fellowshipDocUrl: qOv?.fellowshipDocUrl || cloudLinks?.fellowshipDocUrl || taskEntry?.fellowshipDocUrl,
      punctuationDocUrl: cloudLinks?.punctuationDocUrl || taskEntry?.punctuationDocUrl || "",
      commonTermsUrl: cloudLinks?.commonTermsUrl || "",
      godSaysUrl: cloudLinks?.godSaysUrl || "",
      lordsPrayerUrl: cloudLinks?.lordsPrayerUrl || "",
      rosterSheetUrl: cloudLinks?.rosterSheetUrl || "",
      handoffLangPrefix: qOv?.handoffLangPrefix || cloudLinks?.handoffLangPrefix,
      handoffTemplateUrl: qOv?.handoffTemplateUrl || cloudLinks?.handoffTemplateUrl,
      handoffSpecialProxyNote: cloudLinks?.handoffSpecialProxyNote,
    };
  };

  const buildMergedLinksForCurrentLang = (): LanguageResourceLinks =>
    buildMergedLinksForLang(store.targetLanguage);

  const hasAnyCloudUrl = (lk: LanguageResourceLinks): boolean =>
    Boolean(
      lk.articleCatalogUrl ||
        lk.specialCitationsUrl ||
        lk.bibleSheetUrl ||
        lk.idiomSheetUrl ||
        lk.wordHymnDirUrl ||
        lk.churchHymnDirUrl ||
        lk.hymnSheetUrl ||
        lk.fellowshipDocUrl,
    );

  const fetchFreshLanguageCatalogForLang = async (
    langName: string,
    progressStart = 18,
    progressEnd = 45,
    clearAllLoaderCaches = true,
  ): Promise<void> => {
    const rule = resolvePunctuationRule(langName, store.customRules);
    const mergedLinks = buildMergedLinksForLang(langName);

    if (!hasAnyCloudUrl(mergedLinks)) {
      diagLog.warn("语料加载", `尚未配置「${rule.langName}」的资料链接（可在右上角「设置与云端库」逐项填入或连接云端配置表）`);
      return;
    }

    if (clearAllLoaderCaches) catalogLoader.clearCaches();
    delete store.catalogsByLang[langName];
    delete store.catalogsByLang[rule.langName];

    const langCols = getMergedColsForLang(langName);
    setProgress(progressStart, `正在从云端实时拉取「${rule.langName}」最新资料表...`);

    const cat = await catalogLoader.buildLanguageCatalog(mergedLinks, rule, {
      sharedSheets: store.cloudConfig?.sharedSheets,
      langCols,
      onProgress: (done, total, detail) => {
        const pct = progressStart + ((progressEnd - progressStart) * done) / Math.max(1, total);
        setProgress(pct, detail);
      },
    });

    const fellowUrl = mergedLinks.fellowshipDocUrl;
    if (fellowUrl) {
      const parsedFellow = parseGoogleResourceUrl(fellowUrl, "doc");
      if (parsedFellow) {
        try {
          setProgress(progressEnd, `正在拉取「${rule.langName}」最新《零散片段/神的交通》文档...`);
          const paras = await catalogLoader.loadArticleManuscript(fellowUrl, langCols);
          cat.fellowshipDocsCache = cat.fellowshipDocsCache ?? new Map();
          cat.fellowshipDocsCache.set(fellowUrl, paras);
        } catch (err) {
          diagLog.warn("零散片段", `《神的交通/零散片段》拉取失败: ${err instanceof Error ? err.message : String(err)}`);
        }
      }
    }

    store.catalogsByLang[langName] = cat;
    store.catalogsByLang[rule.langName] = cat;
    diagLog.info(
      "语料加载",
      `[${rule.langName}] 已实时拉取最新云端库：目录 ${cat.articles.length} 篇 / 俗语 ${cat.idioms.length} 条 / 圣经 ${cat.bibleEntries.length} 条 / 诗歌 ${cat.hymns.length} 首`,
    );
  };

  const fetchFreshLanguageCatalogInternal = async (
    progressStart = 18,
    progressEnd = 45,
  ): Promise<void> => fetchFreshLanguageCatalogForLang(store.targetLanguage, progressStart, progressEnd, true);

  const loadTargetLanguageCatalog = async () => {
    try {
      store.busy = true;
      setProgress(10, `准备实时同步「${store.targetLanguage}」最新云端语料...`);
      await fetchFreshLanguageCatalogInternal(15, 95);
      setProgress(100, "云端语料实时同步完成");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("语料加载", msg);
      alert(msg);
    } finally {
      store.busy = false;
      notifyStateChanged();
    }
  };

  const runActiveWorkflow = async () => {
    store.busy = true;
    setProgress(5, "正在检查授权状态并清空旧缓存...");

    try {
      // 1. Always clear all previous caches so every run fetches 100% live cloud data
      catalogLoader.clearCaches();
      delete store.catalogsByLang[store.targetLanguage];

      try {
        const [authStatus, geminiSummary] = await Promise.all([
          hostBridge.getAuthStatus(),
          hostBridge.getGeminiKeySummary(),
        ]);
        store.auth = authStatus;
        store.geminiSummary = geminiSummary;
      } catch {
        // non-fatal
      }

      // 2. Re-fetch online script Google Sheet if user loaded script via online URL
      if (store.activeTab === "script-to-article" && store.s2aScriptUrl.trim()) {
        setProgress(9, "正在从云端重新拉取最新源剧本表格...");
        const fetched = await fetchGoogleSheetTabs(store.s2aScriptUrl.trim());
        setScriptSource("s2a", fetched.title, fetched.sheets, store.s2aScript?.selectedSheetName);
      } else if (store.activeTab === "trilingual-update" && store.tuMode === "dialogue_and_scripture" && store.tuScriptUrl.trim()) {
        setProgress(9, "正在从云端重新拉取最新源剧本表格...");
        const fetched = await fetchGoogleSheetTabs(store.tuScriptUrl.trim());
        setScriptSource("tu", fetched.title, fetched.sheets, store.tuNewScript?.selectedSheetName);
      } else if (store.activeTab === "report-to-article" && store.reportScriptUrl.trim()) {
        setProgress(9, "正在从云端重新拉取最新报道剧本表格...");
        const fetched = await fetchGoogleSheetTabs(store.reportScriptUrl.trim());
        setScriptSource("report", fetched.title, fetched.sheets, store.reportScript?.selectedSheetName);
      } else if (store.activeTab === "extract-scripture" && store.esMode === "ytb_excerpts" && store.esYtbUrl.trim()) {
        setProgress(9, "正在从云端重新拉取最新选段表格...");
        const fetched = await fetchGoogleSheetTabs(store.esYtbUrl.trim());
        setScriptSource("ytb", fetched.title, fetched.sheets, store.esYtbSelectedSheet);
      }

      // 3. Always reload Cloud Workspace Config fresh from cloud when configured
      if (store.cloudConfigUrl) {
        if (store.auth.authorized) {
          setProgress(14, "正在从云端重新拉取最新总配置表...");
          store.cloudConfig = await catalogLoader.loadCloudWorkspaceConfig(store.cloudConfigUrl);
          if (store.cloudConfig.rules?.length) {
            store.customRules = store.cloudConfig.rules;
          }
        } else {
          diagLog.warn(
            "未登录授权",
            "已配置云端配置表链接，但尚未完成 Google 账号登录授权，请点右上角「设置与云端库」点击「登录 Google 账号」",
          );
        }
      }

      // Dedicated multi-script × multi-language batch workflow for Tab 5: 送翻摘内容
      if (store.activeTab === "handoff-extract") {
        // Auto-fetch any pasted Google Sheet URLs if user didn't click "批量拉取" first
        if (store.hoSources.length === 0 && store.hoSourceUrlsText.trim()) {
          const urls = store.hoSourceUrlsText
            .split(/\r?\n/)
            .map((u) => u.trim())
            .filter(Boolean);
          for (let i = 0; i < urls.length; i += 1) {
            setProgress(10 + Math.round((4 * (i + 1)) / urls.length), `正在从云端拉取第 ${i + 1}/${urls.length} 份中英源剧本...`);
            const richSrc = await fetchRichHandoffScriptFromGoogleSheet(urls[i], () =>
              hostBridge.getValidAccessToken(),
            );
            store.hoSources.push(richSrc);
          }
        }
        if (store.hoSources.length === 0) {
          throw new Error("请先在左侧导入至少 1 份中英源剧本 (.xlsx 或 Google 表格链接)");
        }
        if (store.hoSelectedLangs.length === 0) {
          throw new Error("请至少勾选 1 个目标语系");
        }

        setProgress(16, `正在扫描 ${store.hoSources.length} 份源剧本的局部蓝字与特殊代讲行...`);
        const scannedSources = store.hoSources.map((src) => scanSourceScriptForHandoff(src));
        const allArticleHints = [...new Set(scannedSources.flatMap((sc) => sc.articleHints))];
        const allPassagesForAi = scannedSources.flatMap((sc) => sc.passagesForAi);

        const langsToRun = [...store.hoSelectedLangs];
        const generatedWorkbooks: HandoffGeneratedWorkbook[] = [];
        const langSlice = 80 / Math.max(1, langsToRun.length);

        for (let li = 0; li < langsToRun.length; li += 1) {
          const langName = langsToRun[li];
          const lRule = resolvePunctuationRule(langName, store.customRules);
          const lLinks = buildMergedLinksForLang(langName);
          const basePct = 18 + li * langSlice;

          if (hasAnyCloudUrl(lLinks)) {
            if (store.auth.authorized) {
              await fetchFreshLanguageCatalogForLang(
                langName,
                basePct,
                basePct + langSlice * 0.45,
                li === 0,
              );
            } else {
              diagLog.warn(
                "未登录授权",
                `已配置「${lRule.langName}」云端资料链接，但尚未登录 Google 账号，仅使用内置特殊代讲模版。`,
              );
            }
          }

          const lCat = store.catalogsByLang[langName] || store.catalogsByLang[lRule.langName];
          if (lCat && allArticleHints.length > 0 && store.auth.authorized) {
            await preloadMatchingArticlesIntoCatalog(
              allArticleHints,
              (d, t) => {
                setProgress(
                  basePct + langSlice * 0.45 + (langSlice * 0.25 * d) / Math.max(1, t),
                  `[${lRule.langName}] 正在拉取引用单篇 (${d}/${t})...`,
                );
              },
              langName,
            );
          }

          if (lCat && allPassagesForAi.length > 0) {
            await precomputeAiExcerptsIntoCatalog(allPassagesForAi, lCat, lRule, {
              enabled: store.geminiEnabled,
              hasKeys: store.geminiSummary.count > 0,
              model: store.geminiModel,
              rotation: store.geminiRotation,
              onProgress: (d, t) => {
                setProgress(
                  basePct + langSlice * 0.7 + (langSlice * 0.15 * d) / Math.max(1, t),
                  `[${lRule.langName}] Gemini AI 半句/分句对齐 (${d}/${t})...`,
                );
              },
            });
          }

          const langPrefix =
            lLinks.handoffLangPrefix?.trim() || resolveDefaultHandoffPrefix(lRule.langName);

          let tplBytes: Uint8Array | undefined = store.hoLocalTemplatesByLang[langName]?.bytes;
          if (!tplBytes && lLinks.handoffTemplateUrl && store.auth.authorized) {
            try {
              setProgress(basePct + langSlice * 0.88, `[${lRule.langName}] 正在获取云端送翻模版...`);
              tplBytes = await exportGoogleSheetTemplateAsXlsx(lLinks.handoffTemplateUrl, () =>
                hostBridge.getValidAccessToken(),
              );
            } catch (tplErr) {
              diagLog.warn(
                "送翻模版",
                `[${lRule.langName}] 云端送翻模版导出失败，自动回退内置标准送翻模版: ${tplErr instanceof Error ? tplErr.message : String(tplErr)}`,
              );
            }
          }
          if (!tplBytes) {
            tplBytes = await buildBuiltinFallbackHandoffTemplateXlsx(langPrefix);
          }

          for (const sc of scannedSources) {
            const wb = await generateHandoffWorkbookForLanguage({
              scanned: sc,
              target: {
                langName: lRule.langName,
                rule: lRule,
                langPrefix,
                templateXlsxBytes: tplBytes,
                templateCloudUrl: store.hoLocalTemplatesByLang[langName]
                  ? undefined
                  : lLinks.handoffTemplateUrl,
                specialProxyOverride: lLinks.handoffSpecialProxyNote,
                catalog: lCat,
                specialProfiles: store.specialProfiles,
              },
              dateYmd: store.hoDateYmd,
            });
            generatedWorkbooks.push(wb);
          }
        }

        const batchRes: HandoffBatchRunResult = {
          dateYmd: store.hoDateYmd,
          workbooks: generatedWorkbooks,
        };
        store.hoBatchResult = batchRes;
        if (
          !store.hoActiveWorkbookKey ||
          !generatedWorkbooks.some((w) => w.key === store.hoActiveWorkbookKey)
        ) {
          store.hoActiveWorkbookKey = generatedWorkbooks[0]?.key || "";
        }

        const hitSum = generatedWorkbooks.reduce((s, w) => s + w.stats.matchedCount, 0);
        const warnSum = generatedWorkbooks.reduce(
          (s, w) => s + w.stats.warningCount + w.stats.missingCount,
          0,
        );
        setProgress(100, "送翻摘内容批量生成完成！");
        diagLog.info(
          "送翻摘内容",
          `完成：${scannedSources.length} 篇 × ${langsToRun.length} 语系 = ${generatedWorkbooks.length} 份送翻表 | 已摘取 ${hitSum} 处 | 需核对 ${warnSum} 处`,
        );
        return;
      }

      // 4. Always reload target language sheets fresh from cloud on every run
      const pendingLinks = buildMergedLinksForCurrentLang();
      if (hasAnyCloudUrl(pendingLinks)) {
        if (store.auth.authorized) {
          await fetchFreshLanguageCatalogInternal(18, 45);
        } else {
          diagLog.error(
            "需要 Google 授权",
            `已填「${store.targetLanguage}」资料表链接，但尚未登录 Google 账号授权，无法读取云端表格与单篇 .DOCX！请点右上角「设置与云端库」完成登录。`,
          );
        }
      }

      const rule = resolvePunctuationRule(store.targetLanguage, store.customRules);
      const catalog = store.catalogsByLang[store.targetLanguage];

      const onDocTick = (done: number, total: number) => {
        const pct = 45 + (27 * done) / Math.max(1, total);
        setProgress(pct, `正在从云端拉取最新单篇文档 (${done}/${total})...`);
      };

      const aiOpts = {
        enabled: store.geminiEnabled,
        hasKeys: store.geminiSummary.count > 0,
        model: store.geminiModel,
        rotation: store.geminiRotation,
        onProgress: (doneB: number, totalB: number) => {
          const pct = 74 + (16 * doneB) / Math.max(1, totalB);
          setProgress(pct, `正在通过 Gemini AI 精准对齐摘取神的话 (${doneB}/${totalB})...`);
        },
      };

      let result: WorkflowRunResult;
      if (store.activeTab === "script-to-article") {
        if (!store.s2aScript || !store.s2aTemplateDocx) {
          throw new Error("请先上传/拉取剧本表格并选择中英底稿 Word (.docx)");
        }
        setProgress(46, "正在定位并从云端拉取本篇引用的最新单篇文档...");
        await Promise.all([
          preloadMatchingArticlesIntoCatalog(
            store.s2aTemplateDocx.doc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
            onDocTick,
          ),
          preloadMatchingHymnsIntoCatalog(store.s2aTemplateDocx.doc.rows),
          fallbackSearchDriveForUncitedQuotes(store.s2aTemplateDocx.doc.rows),
        ]);
        setProgress(74, "正在执行单篇局部引用精准对齐摘取...");
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(store.s2aTemplateDocx.doc.rows),
          catalog,
          rule,
          aiOpts,
        );
        setProgress(92, "正在执行全文段落对齐、排版着色与批注生成...");
        result = runScriptToArticle({
          langName: store.targetLanguage,
          rule,
          templateDocx: store.s2aTemplateDocx.doc,
          scriptDoc: store.s2aScript.scriptDoc,
          catalog,
          specialProfiles: store.specialProfiles,
          dropEnglishColumn: store.s2aDropEnglishColumn,
        });
      } else if (store.activeTab === "trilingual-update") {
        const isZhEnScope = store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only";
        if (!store.tuOldDocx) {
          throw new Error(
            isZhEnScope
              ? "请先选择「旧中英稿」Word (.docx)"
              : "请先选择「旧三语稿」Word (.docx)",
          );
        }
        if (store.tuMode === "dialogue_and_scripture" && !store.tuNewScript) {
          throw new Error("「完整更新台词和神话和摘自」模式请同时选择新版剧本表格");
        }
        const effectiveBaseDoc = isZhEnScope
          ? store.tuOldDocx.doc
          : (store.tuBaseDocx?.doc ?? store.tuOldDocx.doc);
        setProgress(46, "正在定位并从云端拉取本篇引用的最新单篇文档...");
        await Promise.all([
          preloadMatchingArticlesIntoCatalog(
            effectiveBaseDoc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
            onDocTick,
          ),
          preloadMatchingHymnsIntoCatalog(effectiveBaseDoc.rows),
          fallbackSearchDriveForUncitedQuotes(effectiveBaseDoc.rows),
        ]);
        setProgress(74, "正在执行单篇局部引用精准对齐摘取...");
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(effectiveBaseDoc.rows),
          catalog,
          rule,
          aiOpts,
        );
        setProgress(92, isZhEnScope ? "正在更新中英段落、摘自与批注..." : "正在更新多语段落、摘自与批注...");
        result = runTrilingualUpdate({
          mode: store.tuMode,
          columnScope: store.tuColumnScope,
          langName: store.targetLanguage,
          rule,
          oldTrilingualDocx: store.tuOldDocx.doc,
          zhEnBaseDocx: effectiveBaseDoc,
          newScriptDoc: store.tuNewScript?.scriptDoc,
          catalog,
          specialProfiles: store.specialProfiles,
        });
      } else if (store.activeTab === "report-to-article") {
        if (!store.reportScript || !store.reportDocx) {
          throw new Error("请先上传/拉取报道剧本并选择中英稿 Word (.docx)");
        }
        setProgress(46, "正在定位并从云端拉取本篇引用的最新单篇文档...");
        await Promise.all([
          preloadMatchingArticlesIntoCatalog(
            store.reportDocx.doc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
            onDocTick,
          ),
          preloadMatchingHymnsIntoCatalog(store.reportDocx.doc.rows),
          fallbackSearchDriveForUncitedQuotes(store.reportDocx.doc.rows),
        ]);
        setProgress(74, "正在执行单篇局部引用精准对齐摘取...");
        await precomputeAiExcerptsIntoCatalog(
          collectQuotedPassagesFromDocxRows(store.reportDocx.doc.rows),
          catalog,
          rule,
          aiOpts,
        );
        setProgress(92, "正在生成报道转文三语排版与批注...");
        result = runReportToArticle({
          reportKind: store.reportKind,
          langName: store.targetLanguage,
          rule,
          hostGender: store.reportHostGender,
          proxyVoiceMode: store.reportProxyMode,
          zhEnDocx: store.reportDocx.doc,
          scriptDoc: store.reportScript.scriptDoc,
          speakerPresets: store.speakerPresets,
          catalog,
          specialProfiles: store.specialProfiles,
        });
      } else {
        if (store.esMode === "fellowship_doc") {
          if (!store.esDocx) {
            throw new Error("请先选择交通或报道底稿 Word (.docx)");
          }
          setProgress(46, "正在定位并从云端拉取本篇引用的最新单篇文档...");
          await Promise.all([
            preloadMatchingArticlesIntoCatalog(
              store.esDocx.doc.rows.map((r) => `${r.cells[0]?.text ?? ""}\n${r.cells[1]?.text ?? ""}`),
              onDocTick,
            ),
            preloadMatchingHymnsIntoCatalog(store.esDocx.doc.rows),
            fallbackSearchDriveForUncitedQuotes(store.esDocx.doc.rows),
          ]);
          setProgress(74, "正在执行单篇局部引用精准对齐摘取...");
          await precomputeAiExcerptsIntoCatalog(
            collectQuotedPassagesFromDocxRows(store.esDocx.doc.rows),
            catalog,
            rule,
            aiOpts,
          );
          setProgress(92, "正在生成摘神话摘圣经 Word 对照稿...");
          result = runExtractScriptureDoc({
            mode: "fellowship_doc",
            langName: store.targetLanguage,
            rule,
            baseDocx: store.esDocx.doc,
            catalog,
            specialProfiles: store.specialProfiles,
          });
        } else {
          const sheet = store.esYtbSheets.find((s) => s.name === store.esYtbSelectedSheet);
          if (!sheet) {
            throw new Error("请先上传或拉取 YTB 选段表格");
          }
          setProgress(46, "正在从云端拉取选段引用的最新单篇文档...");
          await preloadMatchingArticlesIntoCatalog(sheet.rows.flat(), onDocTick);
          setProgress(74, "正在执行选段精准对齐摘取...");
          await precomputeAiExcerptsIntoCatalog(
            sheet.rows
              .filter((r) => (r[0] || r[1] || "").trim().length > 10)
              .map((r) => {
                const zhCell = r[0] ?? "";
                const enCell = r[1] ?? "";
                const citeMatch = /——?\s*(《[^》]+》)\s*$/.exec(zhCell.trim());
                return {
                  zh: zhCell,
                  en: enCell,
                  ...(citeMatch ? { citationHint: citeMatch[1] } : {}),
                };
              }),
            catalog,
            rule,
            aiOpts,
          );
          setProgress(92, "正在整理 YTB 选段输出结果...");
          result = runExtractScriptureYtb({
            mode: "ytb_excerpts",
            langName: store.targetLanguage,
            rule,
            grid: sheet.rows,
            catalog,
            specialProfiles: store.specialProfiles,
          });
        }
      }

      setProgress(96, "正在执行 AI 对照英文自检纠偏与复核说明生成...");
      await repairFlaggedRowsWithAi(result, rule, aiOpts);

      setProgress(100, "整理完成！");
      store.resultsByTab[store.activeTab] = result;
      diagLog.info(
        result.modeLabel,
        `完成：共 ${result.stats.totalRows} 行 | 匹配 ${result.stats.matchedCount} | 核对 ${result.stats.warningCount} | 缺失 ${result.stats.missingCount} | 批注 ${result.stats.commentCount}`,
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("任务执行", msg);
      alert(msg);
    } finally {
      store.busy = false;
      notifyStateChanged();
    }
  };

  const escHtml = (s: string) =>
    (s || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  let clearUpdateToastTimer: ReturnType<typeof setTimeout> | null = null;

  const checkAppUpdateAction = async (manual = false) => {
    if (store.updateChecking || store.updateInstalling) return;
    // If user clicked the header button when an update was already found & banner was dismissed, re-open banner immediately
    if (manual && store.updateInfo?.hasUpdate && store.updateBannerDismissed) {
      store.updateBannerDismissed = false;
      notifyStateChanged();
      return;
    }
    store.updateChecking = true;
    store.updateStatusText = "";
    notifyStateChanged();
    try {
      const info = await hostBridge.checkAppUpdate(manual);
      store.updateInfo = info;
      if (info.hasUpdate) {
        store.updateBannerDismissed = false;
        diagLog.info("版本更新", `检测到新版本 v${info.latestVersion}（当前 v${info.currentVersion}）`);
      } else if (manual) {
        store.updateStatusText = `已是最新 v${info.currentVersion}`;
        diagLog.info("版本更新", `当前已是最新版本 v${info.currentVersion}`);
        if (clearUpdateToastTimer) clearTimeout(clearUpdateToastTimer);
        clearUpdateToastTimer = setTimeout(() => {
          store.updateStatusText = "";
          notifyStateChanged();
        }, 4500);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (manual) {
        diagLog.warn("版本更新", `检查更新失败：${msg}`);
        alert(`检查更新失败：${msg}`);
      }
    } finally {
      store.updateChecking = false;
      notifyStateChanged();
    }
  };

  const performOneClickUpdateAction = async () => {
    if (store.updateInstalling) return;
    store.updateInstalling = true;
    store.updateProgressPct = 2;
    store.updateStatusText = "准备开始自动下载更新...";
    notifyStateChanged();

    const pollTimer = setInterval(async () => {
      try {
        const prog = await hostBridge.getUpdateProgress();
        if (prog.percent > 0) store.updateProgressPct = prog.percent;
        if (prog.message) store.updateStatusText = prog.message;
        notifyStateChanged();
      } catch {
        // ignore transient poll error during restart
      }
    }, 350);

    try {
      const res = await hostBridge.performAppUpdate();
      clearInterval(pollTimer);
      if (res.action === "reload-page") {
        store.updateProgressPct = 100;
        store.updateStatusText = `已更新至 v${res.version || ""}，正在自动刷新...`;
        notifyStateChanged();
        setTimeout(() => window.location.reload(), 650);
        return;
      }
      if (res.action === "open-url" && res.url) {
        window.open(res.url, "_blank", "noopener");
        store.updateInstalling = false;
        store.updateStatusText = "";
        notifyStateChanged();
        return;
      }
      if (res.action === "restarting") {
        store.updateProgressPct = 100;
        store.updateStatusText = `更新包下载完成，正在自动安装 v${res.version || ""} 并重启工作台...`;
        notifyStateChanged();
        return;
      }
      if (res.action === "opened-installer") {
        store.updateInstalling = false;
        store.updateProgressPct = 100;
        store.updateStatusText = `已下载并打开 v${res.version || ""} 苹果安装镜像，请将应用拖入 Applications 替换后重新打开`;
        notifyStateChanged();
        return;
      }
      store.updateInstalling = false;
      notifyStateChanged();
    } catch (err) {
      clearInterval(pollTimer);
      store.updateInstalling = false;
      const msg = err instanceof Error ? err.message : String(err);
      diagLog.error("自动更新失败", msg);
      alert(`自动更新失败：${msg}`);
      notifyStateChanged();
    }
  };

  const renderUpdateBanner = () => {
    const info = store.updateInfo;
    if (!info?.hasUpdate || store.updateBannerDismissed) {
      slotUpdateBanner.innerHTML = "";
      return;
    }
    const cleanNoteLine = (info.releaseNotes || "")
      .split(/\r?\n/)
      .map((l) => l.replace(/^[#*\-\s]+/, "").trim())
      .find((l) => l.length > 0 && !/^(?:剧本整理工作台|剧本转文章)/.test(l)) || "支持免手动下载一键自动升级并重启";

    slotUpdateBanner.innerHTML = `
      <div class="update-banner" role="status" aria-live="polite">
        <div class="update-banner-main">
          <div class="update-banner-headline">
            <span class="update-banner-badge">新版本 v${escHtml(info.latestVersion)}</span>
            <strong>发现可用更新（当前版本 v${escHtml(info.currentVersion)}）</strong>
            <span class="update-banner-notes">${escHtml(store.updateInstalling ? store.updateStatusText : cleanNoteLine)}</span>
          </div>
          ${
            store.updateInstalling
              ? `
                <div class="rail-progress-track">
                  <div class="rail-progress-fill" style="inline-size: ${Math.max(3, Math.min(100, store.updateProgressPct))}%"></div>
                </div>
              `
              : ""
          }
        </div>
        <div class="update-banner-actions">
          <button
            type="button"
            id="btn-do-auto-update"
            class="btn btn-primary btn-sm"
            ${store.updateInstalling ? "disabled" : ""}
          >
            ${escHtml(store.updateInstalling ? `更新中 ${store.updateProgressPct}%` : "一键自动更新并重启")}
          </button>
          ${
            info.htmlUrl && !store.updateInstalling
              ? `<a href="${escHtml(info.htmlUrl)}" target="_blank" rel="noopener" class="btn btn-sm">查看更新说明</a>`
              : ""
          }
          ${
            !store.updateInstalling
              ? `<button type="button" id="btn-dismiss-update" class="btn btn-sm">稍后提醒</button>`
              : ""
          }
        </div>
      </div>
    `;

    slotUpdateBanner.querySelector<HTMLButtonElement>("#btn-do-auto-update")?.addEventListener("click", () => {
      void performOneClickUpdateAction();
    });
    slotUpdateBanner.querySelector<HTMLButtonElement>("#btn-dismiss-update")?.addEventListener("click", () => {
      store.updateBannerDismissed = true;
      notifyStateChanged();
    });
  };

  const renderAll = () => {
    renderHeaderBar(slotHeader, {
      onSwitchTab: (tab) => {
        store.activeTab = tab;
        store.statusFilter = "all";
        const isZhEnInTu =
          tab === "trilingual-update" &&
          (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");
        if (isZhEnInTu && resolvePunctuationRule(store.targetLanguage, store.customRules).langCode !== "en") {
          store.lastForeignLanguage = store.targetLanguage;
          store.targetLanguage = "英文";
        } else if (
          !isZhEnInTu &&
          resolvePunctuationRule(store.targetLanguage, store.customRules).langCode === "en" &&
          store.lastForeignLanguage
        ) {
          store.targetLanguage = store.lastForeignLanguage;
        }
        savePrefsToStorage();
        notifyStateChanged();
      },
      onCheckUpdate: () => {
        void checkAppUpdateAction(true);
      },
      onOpenSettings: () =>
        openSettingsDialog(settingsDlg, {
          onLoadCloudConfig: loadCloudConfig,
          onLoadTaskMaster: loadTaskMaster,
          onLoadReportMaster: loadReportMaster,
          onSyncCurrentLang: loadTargetLanguageCatalog,
        }),
    });

    renderUpdateBanner();

    const isPartMergeTab = store.activeTab === "part-merge";
    const isBatchTab =
      store.activeTab === "script-to-article" ||
      store.activeTab === "trilingual-update" ||
      store.activeTab === "report-to-article" ||
      store.activeTab === "extract-scripture";

    workbenchGrid.hidden = isPartMergeTab || isBatchTab;
    slotBatch.hidden = !isBatchTab;
    slotPartMerge.hidden = !isPartMergeTab;

    if (isPartMergeTab) {
      renderPartMergeWorkspace(slotPartMerge, pmLangDlg);
      return;
    }

    if (isBatchTab) {
      renderBatchWorkspace(slotBatch, jobLogDlg, store.activeTab as BatchWorkflowTabId, {
        sheetsClient,
        docsClient,
        catalogLoader,
        buildMergedLinksForLang,
        getMergedColsForLang,
        fetchGoogleSheetTabs,
      });
      return;
    }

    renderSetupPanel(slotRail, {
      onChangeLanguage: (lang) => {
        store.targetLanguage = lang;
        if (resolvePunctuationRule(lang, store.customRules).langCode !== "en") {
          store.lastForeignLanguage = lang;
        }
        savePrefsToStorage();
        notifyStateChanged();
      },
      onLoadCloudCatalog: () => {
        void loadTargetLanguageCatalog();
      },
      onUploadScriptFile: async (target, file) => {
        try {
          // Auto-detect target language from script filename if mentioned (unless locked to English in 2-col 中英 mode)
          const lockedToEn =
            target === "tu" && (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");
          const matchedRule = lockedToEn
            ? undefined
            : BUILTIN_PUNCTUATION_RULES.find((r) =>
                r.aliases.some((al) => al.length >= 2 && /[\u4e00-\u9fa5]/.test(al) && file.name.includes(al)),
              );
          if (matchedRule && matchedRule.langName !== store.targetLanguage) {
            store.targetLanguage = matchedRule.langName;
            if (matchedRule.langCode !== "en") store.lastForeignLanguage = matchedRule.langName;
            savePrefsToStorage();
            diagLog.info("语种识别", `已按文件名自动切换目标语种为「${matchedRule.langName}」`);
          }
          const { sheets } = await parseUploadedScriptFile(file);
          setScriptSource(target, file.name, sheets);
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        }
      },
      onFetchScriptUrl: async (target, url) => {
        if (!url) return;
        if (target === "s2a") store.s2aScriptUrl = url;
        else if (target === "tu") store.tuScriptUrl = url;
        else if (target === "report") store.reportScriptUrl = url;
        else store.esYtbUrl = url;
        try {
          store.busy = true;
          notifyStateChanged();
          const { title, sheets } = await fetchGoogleSheetTabs(url);
          setScriptSource(target, title, sheets);
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        } finally {
          store.busy = false;
          notifyStateChanged();
        }
      },
      onChangeScriptSheet: (target, sheetName) => {
        if (target === "ytb") {
          setScriptSource("ytb", store.esYtbFileName, store.esYtbSheets, sheetName);
        } else {
          const cur =
            target === "s2a"
              ? store.s2aScript
              : target === "tu"
                ? store.tuNewScript
                : store.reportScript;
          if (cur) setScriptSource(target, cur.fileName, cur.sheets, sheetName);
        }
      },
      onUploadDocxFile: async (target, file) => {
        try {
          const bytes = new Uint8Array(await file.arrayBuffer());
          const doc = await parseRichDocx(bytes);
          const item = { fileName: file.name, doc };
          if (target === "s2aTemplate") store.s2aTemplateDocx = item;
          else if (target === "tuOld") store.tuOldDocx = item;
          else if (target === "tuBase") store.tuBaseDocx = item;
          else if (target === "reportDocx") store.reportDocx = item;
          else store.esDocx = item;
          diagLog.info("Word加载", `已加载 ${file.name}（${doc.rows.length} 行 · ${doc.tableColumnCount} 列）`);
          notifyStateChanged();
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        }
      },
      onChangeTuColumnScope: (scope) => {
        store.tuColumnScope = scope;
        const nextIsZhEn = scope === "zh_en" || scope === "en_only";
        const curCode = resolvePunctuationRule(store.targetLanguage, store.customRules).langCode;
        if (nextIsZhEn && curCode !== "en") {
          store.lastForeignLanguage = store.targetLanguage;
          store.targetLanguage = "英文";
        } else if (!nextIsZhEn && curCode === "en" && store.lastForeignLanguage) {
          store.targetLanguage = store.lastForeignLanguage;
        }
        savePrefsToStorage();
        notifyStateChanged();
      },
      onChangeTuMode: (mode) => {
        store.tuMode = mode;
        notifyStateChanged();
      },
      onChangeReportKind: (kind) => {
        store.reportKind = kind;
        notifyStateChanged();
      },
      onChangeHostGender: (gender) => {
        store.reportHostGender = gender;
        notifyStateChanged();
      },
      onChangeProxyMode: (mode) => {
        store.reportProxyMode = mode;
        notifyStateChanged();
      },
      onToggleDropEnglish: (drop) => {
        store.s2aDropEnglishColumn = drop;
        notifyStateChanged();
      },
      onChangeEsMode: (mode) => {
        store.esMode = mode;
        notifyStateChanged();
      },
      onUploadHandoffSources: async (files) => {
        try {
          let added = 0;
          for (let i = 0; i < files.length; i += 1) {
            const f = files[i];
            const bytes = new Uint8Array(await f.arrayBuffer());
            const parsed = await parseRichHandoffScriptXlsx(bytes, f.name);
            store.hoSources.push(parsed);
            added += 1;
          }
          diagLog.info("送翻源剧本", `已导入 ${added} 份中英源剧本（当前共 ${store.hoSources.length} 份）`);
          notifyStateChanged();
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        }
      },
      onFetchHandoffSourceUrls: async (urlsText) => {
        store.hoSourceUrlsText = urlsText;
        const urls = urlsText
          .split(/\r?\n/)
          .map((u) => u.trim())
          .filter(Boolean);
        if (urls.length === 0) return;
        if (!store.auth.authorized) {
          alert("拉取在线 Google 源剧本需要先在右上角「设置与云端库」登录 Google 账号授权（或直接上传本地 .xlsx）。");
          return;
        }
        try {
          store.busy = true;
          notifyStateChanged();
          for (let i = 0; i < urls.length; i += 1) {
            setProgress(Math.round(((i + 1) * 90) / urls.length), `正在拉取第 ${i + 1}/${urls.length} 份在线源剧本...`);
            const parsed = await fetchRichHandoffScriptFromGoogleSheet(urls[i], () =>
              hostBridge.getValidAccessToken(),
            );
            store.hoSources.push(parsed);
          }
          store.hoSourceUrlsText = "";
          diagLog.info("送翻源剧本", `已从 Google 表格拉取 ${urls.length} 份源剧本`);
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        } finally {
          store.busy = false;
          notifyStateChanged();
        }
      },
      onRemoveHandoffSource: (scriptId) => {
        store.hoSources = store.hoSources.filter((s) => s.id !== scriptId);
        notifyStateChanged();
      },
      onClearHandoffSources: () => {
        store.hoSources = [];
        notifyStateChanged();
      },
      onToggleHandoffLang: (langName, checked) => {
        if (checked) {
          if (!store.hoSelectedLangs.includes(langName)) {
            store.hoSelectedLangs = [...store.hoSelectedLangs, langName];
          }
        } else {
          store.hoSelectedLangs = store.hoSelectedLangs.filter((l) => l !== langName);
        }
        savePrefsToStorage();
        notifyStateChanged();
      },
      onSetAllHandoffLangs: (selectAll) => {
        store.hoSelectedLangs = selectAll ? store.hoSelectedLangs : [];
        savePrefsToStorage();
        notifyStateChanged();
      },
      onChangeHandoffLangSearch: (q) => {
        store.hoLangSearch = q;
        notifyStateChanged();
      },
      onUploadHandoffTemplate: async (langName, file) => {
        try {
          const bytes = new Uint8Array(await file.arrayBuffer());
          store.hoLocalTemplatesByLang[langName] = { fileName: file.name, bytes };
          if (!store.hoSelectedLangs.includes(langName)) {
            store.hoSelectedLangs = [...store.hoSelectedLangs, langName];
            savePrefsToStorage();
          }
          diagLog.info("送翻模版", `已为「${langName}」上传本地送翻模版：${file.name}`);
          notifyStateChanged();
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        }
      },
      onClearHandoffTemplate: (langName) => {
        delete store.hoLocalTemplatesByLang[langName];
        notifyStateChanged();
      },
      onChangeHandoffDate: (ymd) => {
        if (/^\d{8}$/.test(ymd)) {
          store.hoDateYmd = ymd;
          notifyStateChanged();
        }
      },
      onRunActiveWorkflow: () => {
        void runActiveWorkflow();
      },
    });

    const renderPreview = () => {
      if (store.activeTab === "handoff-extract") {
        renderHandoffStage(slotStage, {
          onSelectWorkbook: (key) => {
            store.hoActiveWorkbookKey = key;
            renderPreview();
          },
          onToggleShowAllRows: (showAll) => {
            store.hoShowAllRows = showAll;
            renderPreview();
          },
          onChangeSearch: (q) => {
            store.searchText = q;
            renderPreview();
          },
          onChangeDriveFolderUrl: (url) => {
            store.hoDriveFolderUrl = url;
            savePrefsToStorage();
          },
          onEditWorkbookNote: (wbKey, rowIndex, newNote) => {
            const wb = store.hoBatchResult?.workbooks.find((w) => w.key === wbKey);
            if (!wb) return;
            wb.updatedNotesByRowIndex.set(rowIndex, newNote);
            const er = wb.evaluatedRows.find((r) => r.rowIndex === rowIndex);
            if (er) {
              er.noteAfter = newNote;
            }
          },
          onDownloadSingleXlsx: async (wb) => {
            try {
              const bytes = await buildMergedHandoffWorkbookBytes(wb);
              downloadBytes(
                bytes,
                wb.localFileName,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
              );
              diagLog.info("导出送翻表", `已导出 ${wb.localFileName}`);
            } catch (err) {
              alert(err instanceof Error ? err.message : String(err));
            }
          },
          onDownloadAllZip: async (batch) => {
            try {
              store.busy = true;
              setProgress(15, `正在打包 ${batch.workbooks.length} 份送翻表格...`);
              const entries: Array<{ fileName: string; bytes: Uint8Array }> = [];
              const usedNames = new Set<string>();
              for (let i = 0; i < batch.workbooks.length; i += 1) {
                const wb = batch.workbooks[i];
                setProgress(
                  15 + Math.round((75 * (i + 1)) / batch.workbooks.length),
                  `正在合并生成 (${i + 1}/${batch.workbooks.length}) ${wb.localFileName}...`,
                );
                const bytes = await buildMergedHandoffWorkbookBytes(wb);
                let safeName = wb.localFileName;
                if (usedNames.has(safeName)) {
                  safeName = safeName.replace(/\.xlsx$/i, `_${i + 1}.xlsx`);
                }
                usedNames.add(safeName);
                entries.push({ fileName: safeName, bytes });
              }
              const zipBytes = await packMultipleFilesIntoZip(entries);
              const zipName = `送翻摘内容批量导出_${batch.dateYmd}_${entries.length}份.zip`;
              downloadBytes(zipBytes, zipName, "application/zip");
              setProgress(100, "打包导出完成！");
              diagLog.info("批量打包导出", `已导出 ${zipName}`);
            } catch (err) {
              alert(err instanceof Error ? err.message : String(err));
            } finally {
              store.busy = false;
              notifyStateChanged();
            }
          },
          onDeliverToDriveFolder: async (workbooks, folderUrl) => {
            const folderId = parseGoogleDriveFolderId(folderUrl);
            if (!folderId) {
              alert("请先粘贴有效的目标 Google Drive 云端文件夹链接（例如 https://drive.google.com/drive/folders/...）");
              return;
            }
            if (!store.auth.authorized) {
              alert("生成到 Google 云端文件夹需要先点右上角「设置与云端库 → 登录 Google 账号」完成授权。");
              return;
            }
            store.hoDriveFolderUrl = folderUrl;
            savePrefsToStorage();
            try {
              store.busy = true;
              notifyStateChanged();
              let okCount = 0;
              for (let i = 0; i < workbooks.length; i += 1) {
                const wb = workbooks[i];
                setProgress(
                  Math.round(((i + 0.5) * 95) / workbooks.length),
                  `正在向云端文件夹生成 (${i + 1}/${workbooks.length}): ${wb.cloudTitle}...`,
                );
                const mergedBytes = wb.templateCloudUrl
                  ? undefined
                  : await buildMergedHandoffWorkbookBytes(wb);
                const delivered = await deliverHandoffWorkbookToDriveFolder({
                  folderId,
                  outputTitle: wb.cloudTitle,
                  sourceScript: wb.sourceScript,
                  updatedNotesByRowIndex: wb.updatedNotesByRowIndex,
                  templateSpreadsheetUrl: wb.templateCloudUrl,
                  mergedXlsxBytes: mergedBytes,
                  getToken: () => hostBridge.getValidAccessToken(),
                });
                wb.deliveredCloudUrl = delivered.webViewUrl;
                okCount += 1;
                diagLog.info("云端文件夹交付", `已生成: ${delivered.title}`);
              }
              setProgress(100, `已成功生成 ${okCount} 份云端送翻表格！`);
            } catch (err) {
              const msg = err instanceof Error ? err.message : String(err);
              diagLog.error("云端文件夹交付", msg);
              alert(msg);
            } finally {
              store.busy = false;
              notifyStateChanged();
            }
          },
        });
        return;
      }

      renderPreviewStage(slotStage, {
        onChangeFilter: (f) => {
          store.statusFilter = f;
          notifyStateChanged();
        },
        onChangeSearch: (q) => {
          store.searchText = q;
          renderPreview();
        },
        onEditTargetCell: (rowIdx, val) => {
          const res = store.resultsByTab[store.activeTab];
          const item = res?.rows.find((r) => r.rowIndex === rowIdx);
          if (item && res) {
            if (item.targetAfter !== val) {
              item.targetAfter = val;
              item.targetRuns = undefined;
              res.stats = computeStats(res.rows);
            }
          }
        },
        onExportResult: (res) => {
          void handleExport(res);
        },
      });
    };

    renderPreview();
  };

  const handleExport = async (res: WorkflowRunResult) => {
    try {
      if (res.sourceDocx) {
        const bytes = await exportWorkflowResultToDocx(res);
        const safeTitle = (res.title || "整理结果").replace(/[\\/:*?"<>|]/g, "_").slice(0, 60);
        const suffixLang = res.keepTwoColumns ? "中英" : res.langName;
        downloadBytes(
          bytes,
          `${safeTitle}_${suffixLang}_已整理.docx`,
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        );
        diagLog.info("导出Word", `已导出 ${safeTitle}_${suffixLang}_已整理.docx`);
      } else if (res.ytbRows) {
        const csvBytes = buildCsvBytes(res.ytbRows);
        downloadBytes(csvBytes, `YTB选段_${res.langName}_已提取.csv`, "text/csv;charset=utf-8");
        diagLog.info("导出选段", `已导出 YTB选段_${res.langName}_已提取.csv`);
      }
    } catch (err) {
      alert(err instanceof Error ? err.message : String(err));
    }
  };

  subscribeState(renderAll);
  renderAll();

  // Automatically check GitHub Releases for new versions shortly after launch & every 2 hours
  setTimeout(() => {
    void checkAppUpdateAction(false);
  }, 1500);
  setInterval(() => {
    void checkAppUpdateAction(false);
  }, 2 * 60 * 60 * 1000);
}
