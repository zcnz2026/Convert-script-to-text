import { getTodayYmd } from "../catalog/handoff-presets";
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
  handoffLangPrefix?: string;
  handoffTemplateUrl?: string;
  cols?: Partial<PerLanguageSheetColumnConfig>;
}
import type { HandoffBatchRunResult } from "../workflows/handoff-extract";
import type {
  ExtractScriptureMode,
  ReportKind,
  TrilingualUpdateColumnScope,
  TrilingualUpdateMode,
  WorkflowId,
  WorkflowRowStatus,
  WorkflowRunResult,
} from "../workflows/types";
import type { RichHandoffSourceScript } from "../xlsx/handoff-xlsx";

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

  // Tab 2: 多语/三语更新 (4 column scopes × 2 content modes)
  tuColumnScope: TrilingualUpdateColumnScope;
  tuMode: TrilingualUpdateMode;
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
  reportDocx: LoadedDocxSource | null;

  // Tab 4: 摘神话摘圣经章节
  esMode: ExtractScriptureMode;
  esDocx: LoadedDocxSource | null;
  esYtbUrl: string;
  esYtbFileName: string;
  esYtbSheets: ParsedSheetTab[];
  esYtbSelectedSheet: string;

  // Tab 5: 送翻摘内容（多剧本 × 多语系矩阵）
  hoSources: RichHandoffSourceScript[];
  hoSourceUrlsText: string;
  hoSelectedLangs: string[];
  hoLangSearch: string;
  hoLocalTemplatesByLang: Record<string, { fileName: string; bytes: Uint8Array }>;
  hoDateYmd: string;
  hoDriveFolderUrl: string;
  hoActiveWorkbookKey: string;
  hoShowAllRows: boolean;
  hoBatchResult: HandoffBatchRunResult | null;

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
  hoSelectedLangs: string[];
  hoDriveFolderUrl: string;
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
  esDocx: null,
  esYtbUrl: "",
  esYtbFileName: "",
  esYtbSheets: [],
  esYtbSelectedSheet: "",

  hoSources: [],
  hoSourceUrlsText: "",
  hoSelectedLangs:
    saved.hoSelectedLangs && saved.hoSelectedLangs.length > 0
      ? saved.hoSelectedLangs
      : ["乌克兰语"],
  hoLangSearch: "",
  hoLocalTemplatesByLang: {},
  hoDateYmd: getTodayYmd(),
  hoDriveFolderUrl: saved.hoDriveFolderUrl || "",
  hoActiveWorkbookKey: "",
  hoShowAllRows: false,
  hoBatchResult: null,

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
        hoSelectedLangs: store.hoSelectedLangs,
        hoDriveFolderUrl: store.hoDriveFolderUrl,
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
