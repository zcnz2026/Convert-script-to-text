import type { GoogleSheetsClient } from "../google/sheets-client";
import { parseGoogleResourceUrl } from "../google/url-parser";
import { normMatchKey } from "../engine/text-matcher";
import type {
  ArticleCatalogEntry,
  RichSheetGrid,
  SpecialCitationEntry,
} from "./catalog-types";
import type { SpeakerLabelPreset } from "./host-gender-presets";
import { resolvePunctuationRule } from "./lang-presets";
import {
  type LanguageSpecialRuleProfile,
  parseSpecialPointsGrid,
} from "./special-rules";

export interface TaskMasterLanguageEntry {
  langCode: string;
  langName: string;
  citationRegexRaw: string;
  regexDocUrl: string;
  punctuationDocUrl: string;
  articleCatalogSpreadsheetUrl: string;
  fellowshipDocUrl: string;
  bibleSheetUrl: string;
  onlineBibleUrl: string;
  bibleUsageNote: string;
  jehovahNameNote: string;
  catholicBibleNote: string;
}

export interface TaskMasterWorkbookData {
  linksByLangCode: Record<string, TaskMasterLanguageEntry>;
  specialProfiles: LanguageSpecialRuleProfile[];
}

const cellText = (grid: RichSheetGrid, r: number, c: number): string =>
  c >= 0 ? (grid[r]?.[c]?.text?.trim() ?? "") : "";

const cellUrl = (grid: RichSheetGrid, r: number, c: number): string => {
  if (c < 0) return "";
  const cell = grid[r]?.[c];
  if (!cell) return "";
  if (cell.url && cell.url.startsWith("http")) return cell.url.trim();
  return cell.text?.trim().startsWith("http") ? cell.text.trim() : "";
};

function findHeaderCol(hdr: Array<{ text: string }>, patterns: RegExp[], fallback = -1): number {
  for (const pat of patterns) {
    const idx = hdr.findIndex((c) => pat.test(c.text ?? ""));
    if (idx >= 0) return idx;
  }
  return fallback;
}

export function parseTaskMasterLinksGrid(grid: RichSheetGrid): Record<string, TaskMasterLanguageEntry> {
  const out: Record<string, TaskMasterLanguageEntry> = {};
  if (grid.length < 2) return out;

  const hdr = grid[0] || [];
  const colLang = 0;
  const colRegex = findHeaderCol(hdr, [/摘自正则公式/], 2);
  const colRegexDoc = findHeaderCol(hdr, [/正则表达式链接/], 3);
  const colPunctDoc = findHeaderCol(hdr, [/标点符号链接/], 4);
  const colCatalogSheet = findHeaderCol(hdr, [/新版摘自链接/, /书籍.*资料/], 5);
  const colFellowship = findHeaderCol(hdr, [/零散片段|神的交通/], 6);
  const colBibleSheet = findHeaderCol(hdr, [/圣经库链接/], 8);
  const colOnlineBible = findHeaderCol(hdr, [/圣经网链接/], 9);
  const colBibleNote = findHeaderCol(hdr, [/基督教圣经使用/], 12);
  const colJehovahNote = findHeaderCol(hdr, [/耶和华名/], 13);
  const colCatholicNote = findHeaderCol(hdr, [/天主教圣经/], 14);

  for (let r = 1; r < grid.length; r += 1) {
    const langName = cellText(grid, r, colLang);
    if (!langName) continue;
    const rule = resolvePunctuationRule(langName);
    out[rule.langCode] = {
      langCode: rule.langCode,
      langName,
      citationRegexRaw: cellText(grid, r, colRegex),
      regexDocUrl: cellUrl(grid, r, colRegexDoc),
      punctuationDocUrl: cellUrl(grid, r, colPunctDoc),
      articleCatalogSpreadsheetUrl: cellUrl(grid, r, colCatalogSheet),
      fellowshipDocUrl: cellUrl(grid, r, colFellowship),
      bibleSheetUrl: cellUrl(grid, r, colBibleSheet),
      onlineBibleUrl: cellUrl(grid, r, colOnlineBible),
      bibleUsageNote: cellText(grid, r, colBibleNote),
      jehovahNameNote: cellText(grid, r, colJehovahNote),
      catholicBibleNote: cellText(grid, r, colCatholicNote),
    };
  }

  return out;
}

import { colLetterToIndex, type PerLanguageSheetColumnConfig } from "../types/schema-config";

function isSpeakerPrefixEntry(zh: string, en: string): boolean {
  const z = zh.trim();
  const e = en.trim();
  if (!z || z.includes("《") || z.startsWith("——") || z.startsWith("（") || z.startsWith("(")) {
    return false;
  }
  return /[说講][:：]?$/u.test(z) || /\b(?:says|said|say)[,:：]?$/i.test(e);
}

function detectSpecialCitationsColumns(
  grid: RichSheetGrid,
  langName: string,
  cols?: Partial<PerLanguageSheetColumnConfig>,
): {
  startRow: number;
  colZh: number;
  colEn: number;
  colTarget: number;
  colNote: number;
  isEnglishTarget: boolean;
} {
  const rule = resolvePunctuationRule(langName);
  const isEnglishTarget = rule.langCode === "en";
  const hdr = grid[0] || [];
  const hasHeader = hdr.some((c) => /^中文$|^英文$|备注/i.test((c?.text ?? "").trim()));
  const startRow = cols?.specialHeaderRow ? Math.max(1, cols.specialHeaderRow) : hasHeader ? 1 : 0;

  let colZh = hasHeader ? findHeaderCol(hdr, [/^中文$/], 0) : 0;
  let colEn = hasHeader ? findHeaderCol(hdr, [/^英文$/], 1) : 1;
  let colNote = hasHeader ? findHeaderCol(hdr, [/备注/], -1) : 3;

  let colTarget = hasHeader
    ? findHeaderCol(
        hdr,
        [new RegExp(rule.langName.replace(/语$/, ""), "i"), /目标|外文|越南|法|西|波|阿|俄|韩|日|泰|德|意|葡/],
        -1,
      )
    : isEnglishTarget
      ? 1
      : 2;

  if (colTarget < 0) {
    if (isEnglishTarget) colTarget = colEn;
    else colTarget = colNote > 0 && colNote - 1 !== colEn ? colNote - 1 : 2;
  }

  if (cols?.specialZhCol && /^[A-Z]{1,2}$/i.test(cols.specialZhCol.trim())) {
    colZh = colLetterToIndex(cols.specialZhCol, colZh);
  }
  if (cols?.specialEnCol && /^[A-Z]{1,2}$/i.test(cols.specialEnCol.trim())) {
    colEn = colLetterToIndex(cols.specialEnCol, colEn);
  }
  if (cols?.specialTargetCol && /^[A-Z]{1,2}$/i.test(cols.specialTargetCol.trim())) {
    colTarget = colLetterToIndex(cols.specialTargetCol, colTarget);
  }
  if (cols?.specialNoteCol && /^[A-Z]{1,2}$/i.test(cols.specialNoteCol.trim())) {
    colNote = colLetterToIndex(cols.specialNoteCol, colNote);
  }

  return { startRow, colZh, colEn, colTarget, colNote, isEnglishTarget };
}

export function parsePerLangSpecialCitationsGrid(
  grid: RichSheetGrid,
  langName: string,
  cols?: Partial<PerLanguageSheetColumnConfig>,
): SpecialCitationEntry[] {
  const out: SpecialCitationEntry[] = [];
  if (grid.length === 0) return out;

  const { startRow, colZh, colEn, colTarget, colNote, isEnglishTarget } = detectSpecialCitationsColumns(
    grid,
    langName,
    cols,
  );

  for (let r = startRow; r < grid.length; r += 1) {
    const zh = cellText(grid, r, colZh);
    const en = cellText(grid, r, colEn);
    const rawTarget = cellText(grid, r, colTarget);
    const target = isEnglishTarget ? rawTarget || en : rawTarget;
    const note = colNote >= 0 ? cellText(grid, r, colNote) : "";
    if (!zh || !target) continue;
    if (isSpeakerPrefixEntry(zh, en)) continue;

    let scope: "article" | "dash" | "subtitle";
    if (/文章用/.test(note)) {
      scope = "article";
    } else if (/朗诵/.test(note)) {
      scope = "dash";
    } else if (/字幕带/.test(note)) {
      scope = "subtitle";
    } else if (zh.startsWith("——") || en.startsWith("—") || target.startsWith("—") || target.startsWith("–")) {
      scope = "dash";
    } else if (zh.startsWith("（") || zh.startsWith("(") || en.startsWith("(") || target.startsWith("(")) {
      scope = "article";
    } else {
      scope = "subtitle";
    }
    out.push({ zh, en, target, scope });
  }
  return out;
}

export function extractSpeakerPrefixesFromSpecialGrid(
  grid: RichSheetGrid,
  langName: string,
  cols?: Partial<PerLanguageSheetColumnConfig>,
): {
  godSaysText: string;
  fixedTerms: Map<string, string>;
} {
  let godSaysText = "";
  const fixedTerms = new Map<string, string>();
  if (grid.length === 0) return { godSaysText, fixedTerms };

  const { startRow, colZh, colEn, colTarget, isEnglishTarget } = detectSpecialCitationsColumns(
    grid,
    langName,
    cols,
  );

  for (let r = startRow; r < grid.length; r += 1) {
    const zh = cellText(grid, r, colZh);
    const en = cellText(grid, r, colEn);
    const rawTarget = cellText(grid, r, colTarget);
    const target = (isEnglishTarget ? rawTarget || en : rawTarget).trim();
    if (!zh || !target || !isSpeakerPrefixEntry(zh, en)) continue;

    const bareZh = zh.replace(/[：:]$/u, "").trim();
    if (bareZh === "全能神说" && !godSaysText) {
      godSaysText = target;
    }
    if (!fixedTerms.has(zh)) fixedTerms.set(zh, target);
    if (bareZh && !fixedTerms.has(bareZh)) fixedTerms.set(bareZh, target);
    if (bareZh && !fixedTerms.has(`${bareZh}：`)) fixedTerms.set(`${bareZh}：`, target);
    if (en) {
      const lowEn = en.toLowerCase().trim();
      if (!fixedTerms.has(lowEn)) fixedTerms.set(lowEn, target);
      const bareEn = lowEn.replace(/[,:：]$/, "").trim();
      if (bareEn && !fixedTerms.has(bareEn)) fixedTerms.set(bareEn, target);
    }
  }

  return { godSaysText, fixedTerms };
}

export function parseVol4ShortCitationsFromCatalogGrid(
  grid: RichSheetGrid,
  entries: ArticleCatalogEntry[],
): number {
  if (grid.length < 2 || entries.length === 0) return 0;

  let shortZhBracketCol = -1;
  let shortZhDashCol = -1;
  let shortTargetDashCol = -1;
  let shortTargetBracketCol = -1;

  for (let r = 0; r < Math.min(3, grid.length); r += 1) {
    const hdr = grid[r] || [];
    for (let c = 0; c < hdr.length; c += 1) {
      const h = (hdr[c]?.text ?? "").trim();
      if (/缩短|精简|揭示敌基督/.test(h) && !/中文|公式/.test(h)) {
        if (/破折号|单行/.test(h)) shortTargetDashCol = c;
        else if (/括号/.test(h)) shortTargetBracketCol = c;
      } else if (/卷四摘自同步/.test(h)) {
        shortZhBracketCol = c;
      } else if (/卷四摘自导公式/.test(h)) {
        shortZhDashCol = c;
      }
    }
  }

  // Screenshot 4 layout fallback: N(13)=shortZhBracket, O(14)=shortZhDash, P(15)=shortEnDash, Q(16)=shortEnBracket
  const hasWideVol4Cols = grid.some((row) => row.length >= 17 && (row[15]?.text || "").includes("Vol. 4"));
  if (shortTargetDashCol < 0 && hasWideVol4Cols) {
    shortZhBracketCol = 13;
    shortZhDashCol = 14;
    shortTargetDashCol = 15;
    shortTargetBracketCol = 16;
  }

  if (shortTargetDashCol < 0 && shortTargetBracketCol < 0) return 0;

  let attached = 0;
  for (let r = 1; r < grid.length; r += 1) {
    const row = grid[r] || [];
    const shortDash = shortTargetDashCol >= 0 ? (row[shortTargetDashCol]?.text ?? "").trim() : "";
    const shortBrk = shortTargetBracketCol >= 0 ? (row[shortTargetBracketCol]?.text ?? "").trim() : "";
    if (!shortDash && !shortBrk) continue;

    // Match by row text in F/G or N/O
    const candidateKeys = [
      row[0]?.text,
      row[1]?.text,
      row[5]?.text,
      row[6]?.text,
      shortZhBracketCol >= 0 ? row[shortZhBracketCol]?.text : "",
      shortZhDashCol >= 0 ? row[shortZhDashCol]?.text : "",
    ]
      .map((s) => normMatchKey(s ?? ""))
      .filter((k) => k.length >= 6);

    if (candidateKeys.length === 0) continue;

    for (const entry of entries) {
      const eKeys = [entry.zhBracketCite, entry.zhSubtitleCite, entry.zhTitle].map(normMatchKey).filter(Boolean);
      const matched = eKeys.some((ek) => candidateKeys.some((ck) => ek === ck || ek.includes(ck) || ck.includes(ek)));
      if (matched) {
        if (shortDash) entry.targetVol4ShortCite = shortDash;
        if (shortBrk) entry.targetVol4ShortBracketCite = shortBrk;
        attached += 1;
        break;
      }
    }
  }

  return attached;
}

export function parseDigitsLettersGrid(grid: RichSheetGrid): Record<string, string> {
  const map: Record<string, string> = {};
  if (grid.length < 2) return map;

  for (let r = 1; r < grid.length; r += 1) {
    const row = grid[r] || [];
    const src = (row[0]?.text ?? "").trim();
    const tgt = (row[1]?.text ?? "").trim();
    if (!/^[0-9]$/.test(src) || !tgt) continue;
    // Guard against obvious typo in sheet where e.g. 3 maps to the same char already mapped for 2
    if (src === "3" && map["2"] === tgt && tgt === "2") continue;
    map[src] = tgt;
  }
  return map;
}

export function parseReportFilterMasterGrid(grid: RichSheetGrid): SpeakerLabelPreset[] {
  const presets: SpeakerLabelPreset[] = [];
  if (grid.length < 2) return presets;

  const hdr = grid[0] || [];
  const colLang = 0;
  const colIntro = findHeaderCol(hdr, [/主播导语/], 3);
  const colClosing = findHeaderCol(hdr, [/主播结语|主持人结语/], 4);
  const colPerp = findHeaderCol(hdr, [/施暴者/], 5);
  const colHostF = findHeaderCol(hdr, [/阴性单数.*女|女/], 6);
  const colHostM = findHeaderCol(hdr, [/阳性单数.*男|男/], 7);
  const colProxyF = findHeaderCol(hdr, [/1姊妹|姊妹.*阴性/], 8);
  const colProxyM = findHeaderCol(hdr, [/1弟兄|弟兄.*阳性/], 9);
  const colProxyP = findHeaderCol(hdr, [/多人|回国/], 10);

  for (let r = 1; r < grid.length; r += 1) {
    const langName = cellText(grid, r, colLang);
    if (!langName) continue;
    const rule = resolvePunctuationRule(langName);
    const hostF = cellText(grid, r, colHostF);
    const hostM = cellText(grid, r, colHostM);
    if (!hostF && !hostM) continue;

    const ensureColon = (s: string) => (s && !/[:：]$/.test(s) ? `${s}:` : s);

    presets.push({
      langCode: rule.langCode,
      hostFemale: ensureColon(hostF || hostM),
      hostMale: ensureColon(hostM || hostF),
      noteTag: "[NOTE]",
      ...(cellText(grid, r, colIntro) ? { introHeading: cellText(grid, r, colIntro) } : {}),
      ...(cellText(grid, r, colClosing) ? { closingHeading: cellText(grid, r, colClosing) } : {}),
      ...(cellText(grid, r, colPerp) ? { perpetratorHeading: cellText(grid, r, colPerp) } : {}),
      ...(cellText(grid, r, colProxyF) ? { proxyStatementFemale: cellText(grid, r, colProxyF) } : {}),
      ...(cellText(grid, r, colProxyM) ? { proxyStatementMale: cellText(grid, r, colProxyM) } : {}),
      ...(cellText(grid, r, colProxyP) ? { proxyStatementPlural: cellText(grid, r, colProxyP) } : {}),
    });
  }
  return presets;
}

export async function loadTaskMasterWorkbook(
  sheets: GoogleSheetsClient,
  spreadsheetUrlOrId: string,
): Promise<TaskMasterWorkbookData> {
  const parsed = parseGoogleResourceUrl(spreadsheetUrlOrId, "sheet");
  if (!parsed || parsed.kind !== "sheet") {
    throw new Error("无效的《任务表格》Google Sheet 链接或 ID");
  }
  const meta = await sheets.getSpreadsheetMeta(parsed.id);
  const linksTab =
    meta.sheets.find((s) => /各语种链接/.test(s.title)) ??
    (parsed.gid !== null ? meta.sheets.find((s) => s.sheetId === parsed.gid) : undefined) ??
    meta.sheets[0];
  const specialTab = meta.sheets.find((s) => /各语种特殊点/.test(s.title));

  const linksRes = linksTab ? await sheets.fetchRichGrid(parsed.id, linksTab.sheetId) : { grid: [] };
  const specialRes = specialTab ? await sheets.fetchRichGrid(parsed.id, specialTab.sheetId) : { grid: [] };

  const linksByLangCode = parseTaskMasterLinksGrid(linksRes.grid);
  const specialStrings = specialRes.grid.map((row) => row.map((c) => c.text ?? ""));
  const specialProfiles = parseSpecialPointsGrid(specialStrings);

  return { linksByLangCode, specialProfiles };
}

export async function loadReportFilterMasterPresets(
  sheets: GoogleSheetsClient,
  spreadsheetUrlOrId: string,
): Promise<SpeakerLabelPreset[]> {
  const parsed = parseGoogleResourceUrl(spreadsheetUrlOrId, "sheet");
  if (!parsed || parsed.kind !== "sheet") {
    throw new Error("无效的《2026报道类剧本筛选列》Google Sheet 链接或 ID");
  }
  const meta = await sheets.getSpreadsheetMeta(parsed.id);
  const tab =
    meta.sheets.find((s) => /教会名称|开头结尾/.test(s.title)) ??
    (parsed.gid !== null ? meta.sheets.find((s) => s.sheetId === parsed.gid) : undefined) ??
    meta.sheets[0];
  if (!tab) return [];
  const { grid } = await sheets.fetchRichGrid(parsed.id, tab.sheetId);
  return parseReportFilterMasterGrid(grid);
}
