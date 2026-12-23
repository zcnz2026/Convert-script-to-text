import { BUILTIN_PUNCTUATION_RULES, resolvePunctuationRule } from "../catalog/lang-presets";
import { normMatchKey } from "../engine/text-matcher";
import type {
  ExtractScriptureMode,
  TrilingualUpdateColumnScope,
  TrilingualUpdateMode,
  WorkflowId,
} from "./types";

export interface RawBatchCandidateFile {
  id: string;
  fileName: string;
  filePath?: string;
  parentDir: string;
  ext: ".docx" | ".xlsx" | ".csv";
  browserFile?: File;
}

export type CandidateDocxRole = "zh_en_base" | "trilingual_or_old";

export interface AnalyzedCandidateFile extends RawBatchCandidateFile {
  coreKey: string;
  displayCoreTitle: string;
  episodeNum: string;
  docxRole?: CandidateDocxRole;
  detectedLangName?: string;
}

export interface PairedBatchJobDraft {
  title: string;
  detectedLangName?: string;
  primaryDir: string;
  /** Tab 1 & Tab 3: Zh-En base docx; Tab 2: optional Zh-En base docx; Tab 4 (doc): base docx */
  baseDocxFile?: RawBatchCandidateFile;
  /** Tab 2: old trilingual or old Zh-En docx */
  oldDocxFile?: RawBatchCandidateFile;
  /** Tab 1, Tab 2 (Mode B), Tab 3, Tab 4 (YTB): script or YTB sheet (.xlsx/.csv) */
  scriptFile?: RawBatchCandidateFile;
}

const PREFIX_LANG_CHAR_MAP: Record<string, string> = {
  英: "英文",
  西: "西语",
  葡: "葡语",
  法: "法语",
  意: "意大利语",
  俄: "俄语",
  乌: "乌克兰语",
  波: "波兰语",
  菲: "菲律宾语",
  尼: "尼泊尔语",
  罗: "罗马尼亚语",
  印: "印地语",
  缅: "缅甸语",
  匈: "马扎尔语",
  越: "越南语",
  希: "希腊语",
  韩: "韩语",
  德: "德语",
  阿: "阿拉伯语",
  塞: "塞尔维亚语",
  保: "保加利亚语",
  斯: "斯洛伐克语",
  克: "克罗地亚语",
  荷: "荷兰语",
  柬: "高棉语",
  高: "高棉语",
  泰: "泰语",
  格: "格鲁吉亚",
  亚: "亚美尼亚",
  挝: "老挝语",
  老: "老挝语",
  日: "日语",
  蒙: "蒙文",
  苗: "苗语",
};

/**
 * Detects target language from a manuscript or script filename, e.g.:
 * - "24-美西语-45《...》.csv" -> "西语"
 * - "旧中英越_台前九_39_...docx" -> "越南语"
 * - "50-亚美尼亚-661《...》.xlsx" -> "亚美尼亚"
 */
export function detectLanguageFromFileName(fileName: string): string | undefined {
  const base = (fileName || "").replace(/\.[^.]+$/, "");
  if (!base) return undefined;

  if (/美西语|拉美西语|欧西语|西班牙语|西语/.test(base)) return "西语";
  if (/巴葡|欧葡|葡萄牙语|葡语/.test(base)) return "葡语";

  const SHORT_CN_ALIASES: Array<[RegExp, string]> = [
    [/越南语|越语/, "越南语"],
    [/荷兰语|荷语/, "荷兰语"],
    [/缅甸语|缅语/, "缅甸语"],
    [/希腊语|腊语/, "希腊语"],
    [/乌克兰语|乌语/, "乌克兰语"],
    [/菲律宾语|塔加洛语|他加禄语|菲语/, "菲律宾语"],
    [/意大利语|意语/, "意大利语"],
    [/罗马尼亚语|罗语/, "罗马尼亚语"],
    [/波兰语|波语/, "波兰语"],
    [/尼泊尔语|尼语/, "尼泊尔语"],
    [/阿拉伯语|阿语/, "阿拉伯语"],
    [/高棉语|柬埔寨语|柬语/, "高棉语"],
    [/老挝语|挝语|老语/, "老挝语"],
    [/马扎尔语|匈牙利语|匈语/, "马扎尔语"],
    [/克罗地亚语|克罗地亚/, "克罗地亚语"],
    [/亚美尼亚语|亚美尼亚/, "亚美尼亚"],
    [/格鲁吉亚语|格鲁吉亚/, "格鲁吉亚"],
    [/斯洛伐克语|斯洛伐克/, "斯洛伐克语"],
    [/塞尔维亚语|塞尔维亚/, "塞尔维亚语"],
    [/保加利亚语|保加利亚/, "保加利亚语"],
    [/印尼语|印度尼西亚语/, "印尼语"],
    [/苗语/, "苗语"],
    [/蒙文|蒙古语|蒙语/, "蒙文"],
  ];
  for (const [re, targetName] of SHORT_CN_ALIASES) {
    if (re.test(base)) {
      return resolvePunctuationRule(targetName).langName;
    }
  }

  for (const rule of BUILTIN_PUNCTUATION_RULES) {
    if (rule.langCode === "en") continue;
    for (const al of [rule.langName, ...rule.aliases]) {
      if (al.length >= 2 && /[\u4e00-\u9fa5]/.test(al) && base.includes(al)) {
        return rule.langName;
      }
    }
  }

  // Match "中英越_" / "中英泰_" / "中英韩_" / "中英挝_" / "中英法_" / "中英西_"
  const mTri = /中英([\u4e00-\u9fa5])(?=[_\-\s\d]|台前)/.exec(base);
  if (mTri && PREFIX_LANG_CHAR_MAP[mTri[1]]) {
    return PREFIX_LANG_CHAR_MAP[mTri[1]];
  }

  // Match leading ISO code like "FR_..." / "TH_..." / "VI_..."
  const mIso = /^([A-Za-z]{2,3})[_\-\s]/.exec(base);
  if (mIso) {
    const r = resolvePunctuationRule(mIso[1]);
    if (r.langCode !== "en" || /^en$/i.test(mIso[1])) {
      const hit = BUILTIN_PUNCTUATION_RULES.find((x) => x.langCode.toLowerCase() === mIso[1].toLowerCase());
      if (hit) return hit.langName;
    }
  }

  return undefined;
}

/**
 * Classifies whether a `.docx` file is a 2-col/template Zh-En base manuscript (`中英X_...` / `底稿...`)
 * vs an existing trilingual / old target manuscript (`旧...` / `中英越_...`).
 */
export function classifyDocxCandidateRole(fileName: string): CandidateDocxRole {
  const base = (fileName || "").replace(/\.[^.]+$/, "").trim();
  if (/^(?:旧|旧稿|新中英[\u4e00-\u9fa5])/.test(base)) {
    return "trilingual_or_old";
  }
  if (/中英[XxＸｘ](?:[_\-\s]|$)|^(?:底稿|中英底稿|中英稿|中英[_\-\s])/i.test(base)) {
    return "zh_en_base";
  }
  if (/中英[\u4e00-\u9fa5]/.test(base)) {
    return "trilingual_or_old";
  }
  return "zh_en_base";
}

/**
 * Extracts a normalized pairing title key and episode number so files with matching names across
 * `旧中英越_台前九_39_为何我不能坦然接受本分_20260416.docx`,
 * `中英X_台前九_39_为何我不能坦然接受本分_20260726.docx`, and
 * `28-越语-014《为何我不能坦然接受本分》20260305.xlsx`
 * pair automatically into a single batch task.
 */
export function extractCorePairingMeta(fileName: string): {
  coreKey: string;
  displayCoreTitle: string;
  episodeNum: string;
} {
  const noExt = (fileName || "")
    .replace(/\.[^.]+$/, "")
    .replace(/(?:\s*的副本|\s*（副本）|\s*\(副本\)|\s*\(\d+\))+$/g, "")
    .trim();

  // 1. If filename wraps the ENTIRE core title in outer `《...》` (common in script .xlsx/.csv like `24-美西语-45《2027年《赞美之声》...》20261219...csv`), extract it!
  // Guard: do NOT treat an inner show/book name like `中英X_45_2027年《赞美之声》元旦综艺汇演特别报道（上）_20261220` as an outer wrapper when Chinese title text follows `》`!
  const firstOpen = noExt.indexOf("《");
  const lastClose = noExt.lastIndexOf("》");
  const afterLastClose = lastClose >= 0 ? noExt.slice(lastClose + 1).trim() : "";
  const isOuterTitleBracket =
    firstOpen >= 0 &&
    lastClose > firstOpen + 2 &&
    !noExt.startsWith("《") &&
    !/^[\u4e00-\u9fa5（(]/.test(afterLastClose);
  if (isOuterTitleBracket) {
    const inside = noExt.slice(firstOpen + 1, lastClose).trim();
    const beforeBracket = noExt.slice(0, firstOpen);
    const epM = /(?:^|[-_\s])0*(\d{1,4})\s*$/.exec(beforeBracket);
    return {
      coreKey: normMatchKey(inside),
      displayCoreTitle: inside,
      episodeNum: epM ? epM[1] : "",
    };
  }

  // 2. Strip common prefixes & date suffixes from Word manuscript filenames
  let cleaned = noExt
    .replace(/[_\-\s]+20\d{6,7}(?:-\d+)?$/g, "")
    .replace(/[_\-\s]+(?:已整理|对比稿|已提取)$/g, "")
    .replace(/^(?:对比最终稿|最终稿|旧稿?|新|底稿|摘神话)[\s_\-—]*/g, "")
    .replace(/^中英[A-Za-z\u4e00-\u9fa5XxＸｘ][_\-\s]*/g, "")
    .replace(/^(?:台前[一二三四五六七八九十百\d]+|经历见证|福音见证)[_\-\s]*/g, "")
    .trim();

  let episodeNum = "";
  const epLead = /^0*(\d{1,4})(?:[_\-\s　.]+|(?=[\u4e00-\u9fa5]))([\s\S]*)$/.exec(cleaned);
  if (epLead && epLead[2].trim()) {
    episodeNum = epLead[1];
    cleaned = epLead[2].trim();
  }

  const displayCoreTitle = cleaned || noExt;
  return {
    coreKey: normMatchKey(displayCoreTitle),
    displayCoreTitle,
    episodeNum,
  };
}

export function analyzeCandidateFile(raw: RawBatchCandidateFile): AnalyzedCandidateFile {
  const meta = extractCorePairingMeta(raw.fileName);
  const detectedLangName = detectLanguageFromFileName(raw.fileName);
  return {
    ...raw,
    ...meta,
    ...(raw.ext === ".docx" ? { docxRole: classifyDocxCandidateRole(raw.fileName) } : {}),
    ...(detectedLangName ? { detectedLangName } : {}),
  };
}

function titlesMatch(a: AnalyzedCandidateFile, b: AnalyzedCandidateFile): boolean {
  if (a.coreKey && b.coreKey) {
    if (a.coreKey === b.coreKey) return true;
    if (
      a.coreKey.length >= 5 &&
      b.coreKey.length >= 5 &&
      (a.coreKey.includes(b.coreKey) || b.coreKey.includes(a.coreKey))
    ) {
      return true;
    }
  }
  if (a.episodeNum && b.episodeNum && a.episodeNum === b.episodeNum && a.parentDir === b.parentDir) {
    return true;
  }
  return false;
}

/**
 * Pairs a batch of dropped/picked files into ready-to-run task drafts for Tabs 1–4.
 */
export function buildPairedBatchJobs(
  rawFiles: RawBatchCandidateFile[],
  opts: {
    workflowId: WorkflowId;
    tuColumnScope?: TrilingualUpdateColumnScope;
    tuMode?: TrilingualUpdateMode;
    esMode?: ExtractScriptureMode;
    sharedBaseDocx?: RawBatchCandidateFile;
  },
): PairedBatchJobDraft[] {
  const analyzed = rawFiles.map(analyzeCandidateFile);
  const docxList = analyzed.filter((f) => f.ext === ".docx");
  const sheetList = analyzed.filter((f) => f.ext === ".xlsx" || f.ext === ".csv");
  const sharedAnalyzed = opts.sharedBaseDocx ? analyzeCandidateFile(opts.sharedBaseDocx) : undefined;

  // Tab 4: Extract Scripture (single file per job)
  if (opts.workflowId === "extract-scripture") {
    if (opts.esMode === "ytb_excerpts") {
      return sheetList.map((s) => ({
        title: s.displayCoreTitle || s.fileName,
        detectedLangName: s.detectedLangName,
        primaryDir: s.parentDir,
        scriptFile: s,
      }));
    }
    return docxList.map((d) => ({
      title: d.displayCoreTitle || d.fileName,
      detectedLangName: d.detectedLangName,
      primaryDir: d.parentDir,
      baseDocxFile: d,
    }));
  }

  // Tab 1 (Script-to-Article) & Tab 3 (Report-to-Article): pair Script (.xlsx/.csv) + Zh-En Base (.docx)
  // Note: 1 Zh-En Base .docx may pair with multiple language scripts (e.g. Spanish #45 CSV + Thai #45 CSV, or 1 shared report base + 10 language scripts)!
  if (opts.workflowId === "script-to-article" || opts.workflowId === "report-to-article") {
    const jobs: PairedBatchJobDraft[] = [];
    const usedDocxIds = new Set<string>();
    const singleFallbackDocx =
      sharedAnalyzed ?? (docxList.length === 1 ? docxList[0] : undefined);

    for (const s of sheetList) {
      const matchedDocx =
        docxList.find((d) => d.docxRole === "zh_en_base" && titlesMatch(s, d)) ??
        docxList.find((d) => titlesMatch(s, d)) ??
        singleFallbackDocx;
      if (matchedDocx) {
        usedDocxIds.add(matchedDocx.id);
      }
      jobs.push({
        title: s.displayCoreTitle || matchedDocx?.displayCoreTitle || s.fileName,
        detectedLangName: s.detectedLangName || matchedDocx?.detectedLangName,
        primaryDir: s.parentDir || matchedDocx?.parentDir || "",
        scriptFile: s,
        ...(matchedDocx ? { baseDocxFile: matchedDocx } : {}),
      });
    }

    // Any unmatched .docx files become pending jobs waiting for a script file
    for (const d of docxList) {
      if (usedDocxIds.has(d.id)) continue;
      jobs.push({
        title: d.displayCoreTitle || d.fileName,
        detectedLangName: d.detectedLangName,
        primaryDir: d.parentDir,
        baseDocxFile: d,
      });
    }
    return jobs;
  }

  // Tab 2 (Trilingual / Bilingual Zh-En Update)
  const isZhEnTwoCol = opts.tuColumnScope === "zh_en" || opts.tuColumnScope === "en_only";
  if (isZhEnTwoCol) {
    return docxList.map((d) => {
      const matchedScript = sheetList.find((s) => titlesMatch(d, s));
      return {
        title: d.displayCoreTitle || d.fileName,
        detectedLangName: "英文",
        primaryDir: d.parentDir,
        oldDocxFile: d,
        ...(matchedScript ? { scriptFile: matchedScript } : {}),
      };
    });
  }

  // 3-column Trilingual Update: separate old trilingual docs from `中英X` base docs
  const oldDocs = docxList.filter((d) => d.docxRole === "trilingual_or_old");
  const baseDocs = docxList.filter((d) => d.docxRole === "zh_en_base");

  // If user only dropped `.docx` files that didn't have `中英X` vs `旧` distinction (e.g. only 1 docx), treat them as oldDocx
  if (oldDocs.length === 0 && baseDocs.length > 0) {
    return baseDocs.map((d) => {
      const matchedScript = sheetList.find((s) => titlesMatch(d, s));
      return {
        title: d.displayCoreTitle || d.fileName,
        detectedLangName: d.detectedLangName || matchedScript?.detectedLangName,
        primaryDir: d.parentDir,
        oldDocxFile: d,
        ...(matchedScript ? { scriptFile: matchedScript } : {}),
      };
    });
  }

  const jobs: PairedBatchJobDraft[] = [];
  const usedBaseIds = new Set<string>();
  const usedScriptIds = new Set<string>();

  for (const oldD of oldDocs) {
    const matchedBase = baseDocs.find((b) => titlesMatch(oldD, b));
    if (matchedBase) usedBaseIds.add(matchedBase.id);
    const matchedScript = sheetList.find(
      (s) =>
        titlesMatch(oldD, s) &&
        (!oldD.detectedLangName || !s.detectedLangName || oldD.detectedLangName === s.detectedLangName),
    );
    if (matchedScript) usedScriptIds.add(matchedScript.id);
    jobs.push({
      title: oldD.displayCoreTitle || oldD.fileName,
      detectedLangName: oldD.detectedLangName || matchedScript?.detectedLangName,
      primaryDir: oldD.parentDir,
      oldDocxFile: oldD,
      ...(matchedBase ? { baseDocxFile: matchedBase } : {}),
      ...(matchedScript ? { scriptFile: matchedScript } : {}),
    });
  }

  for (const b of baseDocs) {
    if (usedBaseIds.has(b.id)) continue;
    jobs.push({
      title: b.displayCoreTitle || b.fileName,
      detectedLangName: b.detectedLangName,
      primaryDir: b.parentDir,
      baseDocxFile: b,
    });
  }

  for (const s of sheetList) {
    if (usedScriptIds.has(s.id)) continue;
    if (opts.tuMode === "dialogue_and_scripture") {
      jobs.push({
        title: s.displayCoreTitle || s.fileName,
        detectedLangName: s.detectedLangName,
        primaryDir: s.parentDir,
        scriptFile: s,
      });
    }
  }

  return jobs;
}
