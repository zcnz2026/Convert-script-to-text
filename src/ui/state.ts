import {
  mergeWithDefaultPartMergeLanguages,
  type PartMergeLangEntry,
} from "../catalog/part-merge-langs";
import type { LanguageCatalog } from "../catalog/catalog-types";
import {
  BUILTIN_SPEAKER_LABEL_PRESETS,
  type HostGender,
  type ProxyVoiceMode,
  type SpeakerLabelPreset,
} from "../catalog/host-gender-presets";
import { BUILTIN_PUNCTUATION_RULES, resolvePunctuationRule } from "../catalog/lang-presets";
import type { TaskMasterLanguageEntry } from "../catalog/master-tables-loader";
import {
  BUILTIN_SPECIAL_PROFILES,
  type LanguageSpecialRuleProfile,
} from "../catalog/special-rules";
import type { RichDocxDocument } from "../docx/docx-model";
import type { ExtendedScriptDocument, ParsedSheetTab } from "../docx/script-table-reader";
import type { AppUpdateInfo } from "../platform/bridge";
import type { KeyRotationStrategy, OAuthSessionInfo } from "../types/config";
import type { PunctuationRule } from "../types/domain";
import type { CloudWorkspaceConfig, PerLanguageSheetColumnConfig } from "../types/schema-config";
import type { RawBatchCandidateFile } from "../workflows/batch-pairing";
import type { PartInputDoc, PartOutputMode, PartQuoteMode } from "../workflows/part-merge";
import type {
  ExtractScriptureMode,
  ExtractScripturePlacementMode,
  ReportKind,
  TrilingualUpdateColumnScope,
  TrilingualUpdateMode,
  WorkflowId,
  WorkflowRowStatus,
  WorkflowRunResult,
  WorkflowRunStats,
} from "../workflows/types";

function getTodayYmd(): string {
  const now = new Date();
  const yyyy = String(now.getFullYear());
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  return `${yyyy}${mm}${dd}`;
}

export interface QuickLangOverride {
  articleCatalogUrl?: string;
  specialCitationsUrl?: string;
  bibleSheetUrl?: string;
  wordHymnDirUrl?: string;
  churchHymnDirUrl?: string;
  idiomSheetUrl?: string;
  onlineBibleBackupUrl?: string;
  catholicBibleUrl?: string;
  digitsSheetUrl?: string;
  fellowshipDocUrl?: string;
  hymnSheetUrl?: string;
  cols?: Partial<PerLanguageSheetColumnConfig>;
}

export type BatchWorkflowTabId =
  | "script-to-article"
  | "trilingual-update"
  | "report-to-article"
  | "extract-scripture";

export type BatchJobStatus =
  | "pending"
  | "queued"
  | "running"
  | "stopped"
  | "done"
  | "failed";

export interface BatchJobLogEntry {
  ts: string;
  level: "info" | "warn" | "error";
  message: string;
}

export interface BatchQueueJob {
  id: string;
  tabId: BatchWorkflowTabId;
  selected: boolean;
  title: string;
  langName: string;
  primaryDir: string;
  baseDocxFile?: RawBatchCandidateFile;
  oldDocxFile?: RawBatchCandidateFile;
  scriptFile?: RawBatchCandidateFile;
  onlineBaseDocxUrl?: string;
  onlineScriptUrl?: string;
  selectedSheetName?: string;
  availableSheetNames?: string[];
  status: BatchJobStatus;
  queuePosition?: number;
  stageCurrent: number;
  stageTotal: number;
  stageLabel: string;
  startedAtMs?: number;
  elapsedMs: number;
  errorMsg?: string;
  stats?: WorkflowRunStats;
  savedOutputPath?: string;
  savedDiffPath?: string;
  savedGodWordsPath?: string;
  logs: BatchJobLogEntry[];
  abortController?: AbortController;
}

export interface LoadedScriptSource {
  fileName: string;
  sheets: ParsedSheetTab[];
  selectedSheetName: string;
  scriptDoc: ExtendedScriptDocument;
}

export interface LoadedDocxSource {
  fileName: string;
  doc: RichDocxDocument;
}

export interface AppState {
  activeTab: WorkflowId;
  targetLanguage: string;
  lastForeignLanguage: string;
  auth: OAuthSessionInfo;
  geminiEnabled: boolean;
  geminiModel: string;
  geminiRotation: KeyRotationStrategy;
  geminiSummary: { count: number; maskedKeys: string[] };
  themeMode: "system" | "light" | "dark";
  cloudConfigUrl: string;
  cloudConfig: CloudWorkspaceConfig | null;
  taskMasterUrl: string;
  taskMasterLinks: Record<string, TaskMasterLanguageEntry>;
  reportFilterMasterUrl: string;
  quickLangOverrides: Record<string, QuickLangOverride>;
  catalogsByLang: Record<string, LanguageCatalog>;
  customRules: PunctuationRule[];
  specialProfiles: LanguageSpecialRuleProfile[];
  speakerPresets: SpeakerLabelPreset[];

  // Tab 1: 剧转文
  s2aScriptUrl: string;
  s2aScript: LoadedScriptSource | null;
  s2aTemplateDocx: LoadedDocxSource | null;
  s2aDropEnglishColumn: boolean;

  // Tab 2: 多语/三语更新
  tuColumnScope: TrilingualUpdateColumnScope;
  tuMode: TrilingualUpdateMode;
  tuUpdateBible: boolean;
  tuOldDocx: LoadedDocxSource | null;
  tuBaseDocx: LoadedDocxSource | null;
  tuScriptUrl: string;
  tuNewScript: LoadedScriptSource | null;

  // Tab 3: 报道转文
  reportKind: ReportKind;
  reportHostGender: HostGender;
  reportProxyMode: ProxyVoiceMode;
  reportScriptUrl: string;
  reportScript: LoadedScriptSource | null;
  reportDocx: LoadedScriptSource extends never ? never : LoadedDocxSource | null;

  // Tab 4: 摘神话摘圣经章节
  esMode: ExtractScriptureMode;
  esPlacementMode: ExtractScripturePlacementMode;
  esDocx: LoadedDocxSource | null;
  esYtbUrl: string;
  esYtbFileName: string;
  esYtbSheets: ParsedSheetTab[];
  esYtbSelectedSheet: string;

  // Local English HTML Compilation Library (《话在肉身显现》最新稿)
  localEnHtmlDir: string;
  enHtmlCatalog: LanguageCatalog | null;
  enHtmlLoadedDir: string;
  enHtmlArticleCount: number;

  // Batch queue state for Tabs 1-4
  batchConcurrency: number;
  batchOutputDirs: Partial<Record<BatchWorkflowTabId, string>>;
  batchJobsByTab: Record<BatchWorkflowTabId, BatchQueueJob[]>;
  sharedBaseDocxByTab: Partial<Record<BatchWorkflowTabId, RawBatchCandidateFile>>;
  batchScriptUrls: Record<BatchWorkflowTabId, string>;
  batchManifestUrls: Partial<Record<BatchWorkflowTabId, string>>;
  activeLogDialogJobId: string;

  // Tab 5: 分part稿整理/合并 & 批量拆part
  pmSubTab: "merge" | "split";
  pmFiles: PartInputDoc[];
  pmManualOrder: boolean;
  pmForceMergeByFolder: boolean;
  pmOutputDir: string;
  pmLangCode: string;
  pmLockLang: boolean;
  pmTriPrefix: string;
  pmDateYmd: string;
  pmQuoteMode: PartQuoteMode;
  pmOutputMode: PartOutputMode;
  pmExportMonolingual: boolean;
  pmDeleteComments: boolean;
  pmEnableAi: boolean;
  pmSyncRed: boolean;
  pmLanguages: PartMergeLangEntry[];
  pmRecentLangs: string[];
  pmSplitWholeFiles: PartInputDoc[];
  pmSplitRefFiles: PartInputDoc[];
  pmSplitRefDir: string;
  pmSplitOutDir: string;
  pmSplitDateYmd: string;
  pmRunning: boolean;
  pmProgressPct: number;
  pmStageText: string;
  pmLogs: string[];

  // App auto-update state
  updateChecking: boolean;
  updateInstalling: boolean;
  updateProgressPct: number;
  updateStatusText: string;
  updateBannerDismissed: boolean;
  updateInfo: AppUpdateInfo | null;

  // Run & preview state
  busy: boolean;
  progressPercent: number;
  progressLabel: string;
  statusFilter: "all" | WorkflowRowStatus | "commented";
  searchText: string;
  resultsByTab: Partial<Record<WorkflowId, WorkflowRunResult>>;
}

const STORAGE_KEY = "script_organizer_prefs_v1";

function loadSavedPrefs(): Partial<{
  targetLanguage: string;
  lastForeignLanguage: string;
  tuColumnScope: TrilingualUpdateColumnScope;
  tuUpdateBible: boolean;
  esPlacementMode: ExtractScripturePlacementMode;
  localEnHtmlDir: string;
  batchConcurrency: number;
  batchOutputDirs: Partial<Record<BatchWorkflowTabId, string>>;
  geminiEnabled: boolean;
  geminiModel: string;
  geminiRotation: KeyRotationStrategy;
  cloudConfigUrl: string;
  taskMasterUrl: string;
  reportFilterMasterUrl: string;
  quickLangOverrides: Record<string, QuickLangOverride>;
  themeMode: "system" | "light" | "dark";
  speakerPresets: SpeakerLabelPreset[];
  specialProfiles: LanguageSpecialRuleProfile[];
  pmSubTab: "merge" | "split";
  pmOutputDir: string;
  pmLangCode: string;
  pmLockLang: boolean;
  pmTriPrefix: string;
  pmQuoteMode: PartQuoteMode;
  pmOutputMode: PartOutputMode;
  pmExportMonolingual: boolean;
  pmDeleteComments: boolean;
  pmEnableAi: boolean;
  pmEnableAiV2: boolean;
  pmSyncRed: boolean;
  pmLanguages: PartMergeLangEntry[];
  pmRecentLangs: string[];
  pmSplitRefDir: string;
  pmSplitOutDir: string;
}> {
  if (typeof localStorage === "undefined") return {};
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}

const saved = loadSavedPrefs();

export const store: AppState = {
  activeTab: "script-to-article",
  targetLanguage: resolvePunctuationRule(saved.targetLanguage || "越南语").langName,
  lastForeignLanguage:
    saved.lastForeignLanguage ||
    (saved.targetLanguage && resolvePunctuationRule(saved.targetLanguage).langCode !== "en"
      ? resolvePunctuationRule(saved.targetLanguage).langName
      : "越南语"),
  auth: {
    hasClientJson: false,
    authorized: false,
    email: "",
    clientIdMasked: "",
    expiresAt: 0,
  },
  geminiEnabled: saved.geminiEnabled ?? true,
  geminiModel:
    saved.geminiModel && !/gemini-(?:1\.5|2\.0|2\.5)/i.test(saved.geminiModel)
      ? saved.geminiModel
      : "gemini-3.8-flash",
  geminiRotation: saved.geminiRotation || "round_robin",
  geminiSummary: { count: 0, maskedKeys: [] },
  themeMode: saved.themeMode || "system",
  cloudConfigUrl: saved.cloudConfigUrl || "",
  cloudConfig: null,
  taskMasterUrl: saved.taskMasterUrl || "",
  taskMasterLinks: {},
  reportFilterMasterUrl: saved.reportFilterMasterUrl || "",
  quickLangOverrides: saved.quickLangOverrides || {},
  catalogsByLang: {},
  customRules: [],
  specialProfiles: saved.specialProfiles?.length
    ? saved.specialProfiles
    : [...BUILTIN_SPECIAL_PROFILES],
  speakerPresets: saved.speakerPresets?.length
    ? saved.speakerPresets
    : [...BUILTIN_SPEAKER_LABEL_PRESETS],

  s2aScriptUrl: "",
  s2aScript: null,
  s2aTemplateDocx: null,
  s2aDropEnglishColumn: false,

  tuColumnScope:
    saved.tuColumnScope === "en_target"
      ? "target_only"
      : (saved.tuColumnScope || "zh_en_target"),
  tuMode: "scripture_only",
  tuUpdateBible: saved.tuUpdateBible ?? false,
  tuOldDocx: null,
  tuBaseDocx: null,
  tuScriptUrl: "",
  tuNewScript: null,

  reportKind: "interview",
  reportHostGender: "auto",
  reportProxyMode: "none",
  reportScriptUrl: "",
  reportScript: null,
  reportDocx: null,

  esMode: "fellowship_doc",
  esPlacementMode: saved.esPlacementMode || "column3",
  esDocx: null,
  esYtbUrl: "",
  esYtbFileName: "",
  esYtbSheets: [],
  esYtbSelectedSheet: "",

  localEnHtmlDir: saved.localEnHtmlDir || "",
  enHtmlCatalog: null,
  enHtmlLoadedDir: "",
  enHtmlArticleCount: 0,

  batchConcurrency: saved.batchConcurrency && saved.batchConcurrency >= 1 ? saved.batchConcurrency : 2,
  batchOutputDirs: saved.batchOutputDirs ?? {},
  batchJobsByTab: {
    "script-to-article": [],
    "trilingual-update": [],
    "report-to-article": [],
    "extract-scripture": [],
  },
  sharedBaseDocxByTab: {},
  batchScriptUrls: {
    "script-to-article": "",
    "trilingual-update": "",
    "report-to-article": "",
    "extract-scripture": "",
  },
  batchManifestUrls: {},
  activeLogDialogJobId: "",

  pmSubTab: "merge",
  pmFiles: [],
  pmManualOrder: false,
  pmForceMergeByFolder: false,
  pmOutputDir:
    saved.pmOutputDir && !/^[A-Za-z]:[\\/]?$/.test(saved.pmOutputDir.trim())
      ? saved.pmOutputDir.trim()
      : "",
  pmLangCode: saved.pmLangCode || "AUTO",
  pmLockLang: saved.pmLockLang ?? false,
  pmTriPrefix: saved.pmTriPrefix || "",
  pmDateYmd: getTodayYmd(),
  pmQuoteMode: saved.pmQuoteMode || "auto",
  pmOutputMode: saved.pmOutputMode || "merged_only",
  pmExportMonolingual: saved.pmExportMonolingual ?? true,
  pmDeleteComments: saved.pmDeleteComments ?? false,
  pmEnableAi: saved.pmEnableAiV2 ?? false,
  pmSyncRed: saved.pmSyncRed ?? true,
  pmLanguages: mergeWithDefaultPartMergeLanguages(saved.pmLanguages),
  pmRecentLangs: Array.isArray(saved.pmRecentLangs) ? saved.pmRecentLangs : [],
  pmSplitWholeFiles: [],
  pmSplitRefFiles: [],
  pmSplitRefDir: saved.pmSplitRefDir || "",
  pmSplitOutDir: saved.pmSplitOutDir || "",
  pmSplitDateYmd: getTodayYmd(),
  pmRunning: false,
  pmProgressPct: 0,
  pmStageText: "状态: 就绪（拖入分篇文件夹或含多 Part 表格的 .docx 稿件后点击执行）",
  pmLogs: [
    "提示: 支持多份分篇文档 (Part 1..N) 按序整理/合并，也支持单个文档内包含多段 Part 标题与表格自动合并统一列宽。",
  ],

  updateChecking: false,
  updateInstalling: false,
  updateProgressPct: 0,
  updateStatusText: "",
  updateBannerDismissed: false,
  updateInfo: null,

  busy: false,
  progressPercent: 0,
  progressLabel: "",
  statusFilter: "all",
  searchText: "",
  resultsByTab: {},
};

export function savePrefsToStorage(): void {
  if (typeof localStorage === "undefined") return;
  try {
    localStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        targetLanguage: store.targetLanguage,
        lastForeignLanguage: store.lastForeignLanguage,
        tuColumnScope: store.tuColumnScope,
        tuUpdateBible: store.tuUpdateBible,
        esPlacementMode: store.esPlacementMode,
        localEnHtmlDir: store.localEnHtmlDir,
        batchConcurrency: store.batchConcurrency,
        batchOutputDirs: store.batchOutputDirs,
        geminiEnabled: store.geminiEnabled,
        geminiModel: store.geminiModel,
        geminiRotation: store.geminiRotation,
        cloudConfigUrl: store.cloudConfigUrl,
        taskMasterUrl: store.taskMasterUrl,
        reportFilterMasterUrl: store.reportFilterMasterUrl,
        quickLangOverrides: store.quickLangOverrides,
        themeMode: store.themeMode,
        speakerPresets: store.speakerPresets,
        specialProfiles: store.specialProfiles,
        pmSubTab: store.pmSubTab,
        pmOutputDir: store.pmOutputDir,
        pmLangCode: store.pmLangCode,
        pmLockLang: store.pmLockLang,
        pmTriPrefix: store.pmTriPrefix,
        pmQuoteMode: store.pmQuoteMode,
        pmOutputMode: store.pmOutputMode,
        pmExportMonolingual: store.pmExportMonolingual,
        pmDeleteComments: store.pmDeleteComments,
        pmEnableAi: store.pmEnableAi,
        pmEnableAiV2: store.pmEnableAi,
        pmSyncRed: store.pmSyncRed,
        pmLanguages: store.pmLanguages,
        pmRecentLangs: store.pmRecentLangs,
        pmSplitRefDir: store.pmSplitRefDir,
        pmSplitOutDir: store.pmSplitOutDir,
      }),
    );
  } catch {
    // ignore storage quota errors
  }
}

export function getAllLanguageNames(): string[] {
  const fromRules = BUILTIN_PUNCTUATION_RULES.map((r) => r.langName);
  const fromCloud = Object.keys(store.cloudConfig?.linksByLang ?? {});
  return [...new Set([...fromRules, ...fromCloud])];
}

const listeners = new Set<() => void>();

export function subscribeState(fn: () => void): () => void {
  listeners.add(fn);
  return () => {
    listeners.delete(fn);
  };
}

export function notifyStateChanged(): void {
  for (const fn of listeners) {
    fn();
  }
}
