import type { DocxCellSemantic, DocxRun, RichDocxDocument } from "../docx/docx-model";
import type { ExtendedScriptDocument } from "../docx/script-table-reader";
import type { LanguageCatalog, RichSheetGrid } from "../catalog/catalog-types";
import type {
  HostGender,
  ProxyVoiceMode,
  SpeakerLabelPreset,
} from "../catalog/host-gender-presets";
import type { LanguageSpecialRuleProfile } from "../catalog/special-rules";
import type { PunctuationRule } from "../types/domain";

export type WorkflowId =
  | "script-to-article"
  | "trilingual-update"
  | "report-to-article"
  | "extract-scripture"
  | "part-merge";

export type TrilingualUpdateMode = "scripture_only" | "dialogue_and_scripture";

export type TrilingualUpdateColumnScope =
  | "zh_en_target" // 中英外（3列全更新）
  | "target_only" // 只更外文（3列稿：只更新第3列外文，中英两列均不更新）
  | "en_target" // 兼容保留：英外（中文不更）
  | "zh_en" // 中英（2列稿：中文+英文同时更新）
  | "en_only"; // 仅英文（2列稿：只更新英文，中文不更新）

export type ReportKind = "interview" | "church_life" | "persecution";

export type ExtractScriptureMode = "fellowship_doc" | "ytb_excerpts";

export type ExtractScripturePlacementMode = "column3" | "comment_only";

export type WorkflowRowStatus = "matched" | "warning" | "missing" | "skipped";

export interface WorkflowRowPreview {
  rowIndex: number;
  semantic: DocxCellSemantic | "ytb_row";
  status: WorkflowRowStatus;
  chinese: string;
  english: string;
  targetBefore: string;
  targetAfter: string;
  targetRuns?: DocxRun[];
  chineseAfter?: string;
  chineseRuns?: DocxRun[];
  englishAfter?: string;
  englishRuns?: DocxRun[];
  matchedScriptLines?: string[];
  note: string;
  comment?: string;
  commentRuns?: DocxRun[];
  commentColIndex?: number;
}

export interface WorkflowRunStats {
  totalRows: number;
  matchedCount: number;
  warningCount: number;
  missingCount: number;
  skippedCount: number;
  commentCount: number;
}

export interface WorkflowRunResult {
  workflowId: WorkflowId;
  title: string;
  langName: string;
  modeLabel: string;
  rows: WorkflowRowPreview[];
  stats: WorkflowRunStats;
  sourceDocx?: RichDocxDocument;
  sourceScript?: ExtendedScriptDocument;
  ytbRows?: string[][];
  ytbTargetColIndex?: number;
  isRtl: boolean;
  dropEnglishColumn?: boolean;
  keepTwoColumns?: boolean;
  columnScope?: TrilingualUpdateColumnScope;
  placementMode?: ExtractScripturePlacementMode;
}

export interface ScriptToArticleInput {
  langName: string;
  rule: PunctuationRule;
  templateDocx: RichDocxDocument;
  scriptDoc: ExtendedScriptDocument;
  catalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
  dropEnglishColumn?: boolean;
}

export interface TrilingualUpdateInput {
  mode: TrilingualUpdateMode;
  columnScope?: TrilingualUpdateColumnScope;
  updateBible?: boolean;
  langName: string;
  rule: PunctuationRule;
  oldTrilingualDocx: RichDocxDocument;
  zhEnBaseDocx?: RichDocxDocument;
  newScriptDoc?: ExtendedScriptDocument;
  catalog?: LanguageCatalog;
  enHtmlCatalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
}

export interface ReportToArticleInput {
  reportKind: ReportKind;
  langName: string;
  rule: PunctuationRule;
  hostGender: HostGender;
  proxyVoiceMode?: ProxyVoiceMode;
  zhEnDocx: RichDocxDocument;
  scriptDoc: ExtendedScriptDocument;
  companionSheets?: Array<{ name: string; rows: string[][] }>;
  speakerPresets?: SpeakerLabelPreset[];
  catalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
}

export interface ExtractScriptureDocInput {
  mode: "fellowship_doc";
  placementMode?: ExtractScripturePlacementMode;
  langName: string;
  rule: PunctuationRule;
  baseDocx: RichDocxDocument;
  catalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
}

export interface ExtractScriptureYtbInput {
  mode: "ytb_excerpts";
  langName: string;
  rule: PunctuationRule;
  grid: string[][] | RichSheetGrid;
  catalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
}
