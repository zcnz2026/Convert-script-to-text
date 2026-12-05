import type {
  ArticleCatalogEntry,
  BibleEntry,
  CitationPair,
  IdiomEntry,
  RichSheetGrid,
} from "./catalog-types";
import {
  findLangColumn,
  parseHymnCatalogIndexSheet,
  parseHymnCitationsSheet,
  parseHymnSheet,
  parseLordsPrayerSheet,
  parseRosterSheet,
  parseWordCitationsSheet,
  stripLeadingHymnNumber,
  type ParsedLordsPrayerResult,
} from "./citation-parsers";
import {
  colLetterToIndex,
  DEFAULT_LANG_SHEET_COLS,
  DEFAULT_SHARED_SHEETS_CONFIG,
  type PerLanguageSheetColumnConfig,
  type SharedSheetsConfig,
} from "../types/schema-config";

export {
  parseHymnCatalogIndexSheet,
  parseHymnCitationsSheet,
  parseHymnSheet,
  parseLordsPrayerSheet,
  parseRosterSheet,
  parseWordCitationsSheet,
  stripLeadingHymnNumber,
  type ParsedLordsPrayerResult,
};

const txt = (grid: RichSheetGrid, r: number, c: number) =>
  c >= 0 ? (grid[r]?.[c]?.text?.trim() ?? "") : "";

const urlOf = (grid: RichSheetGrid, r: number, c: number) => {
  if (c < 0) return "";
  const cell = grid[r]?.[c];
  if (!cell) return "";
  if (cell.url?.startsWith("http")) return cell.url.trim();
  return cell.text?.trim().startsWith("http") ? cell.text.trim() : "";
};

const optColIdx = (letter: string | undefined, fallback: number): number => {
  if (letter === undefined) return fallback;
  const t = letter.trim();
  if (!t || /^(无|空|none|-|—)$/i.test(t)) return -1;
  return colLetterToIndex(t, fallback);
};

function extractTitleFromZhCite(cite: string): string {
  let cleaned = (cite || "").replace(/^——/, "").trim();
  if ((cleaned.startsWith("（") && cleaned.endsWith("）")) || (cleaned.startsWith("(") && cleaned.endsWith(")"))) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  if (cleaned.startsWith("《") && cleaned.endsWith("》")) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  if (!cleaned) return "";
  const parts = cleaned.split(/[・·]/).map((s) => s.trim()).filter(Boolean);
  return parts[parts.length - 1] || cleaned;
}

export function parseArticleCatalogSheet(
  grid: RichSheetGrid,
  cfg?: Partial<PerLanguageSheetColumnConfig>,
): ArticleCatalogEntry[] {
  const entries: ArticleCatalogEntry[] = [];
  if (grid.length < 2) return entries;

  const isExplicitCol = (letter?: string) => {
    const t = (letter || "").trim();
    return Boolean(t && /^[A-Za-z]{1,2}$/.test(t) && !/^AUTO$/i.test(t));
  };
  const isDisabledCol = (letter?: string) => {
    const t = (letter || "").trim();
    return /^(无|空|none|-|—)$/i.test(t);
  };

  let headerIdx = Math.max(0, ((cfg?.catalogHeaderRow ?? DEFAULT_LANG_SHEET_COLS.catalogHeaderRow) || 1) - 1);
  // Auto-detect header row in first 3 rows
  let bestHdrScore = -1;
  for (let r = 0; r < Math.min(grid.length, 3); r += 1) {
    const score = (grid[r] || []).filter((c) =>
      /中文|英文|英语|摘自|标题|网页版|链接|破折号|括号|from|揭示敌基督/i.test(c.text.trim()),
    ).length;
    if (score > bestHdrScore) {
      bestHdrScore = score;
      headerIdx = r;
    }
  }

  const hdr = grid[headerIdx] || [];
  const findHdr = (re: RegExp, excludeRe?: RegExp) =>
    hdr.findIndex((c) => {
      const t = c.text.trim();
      return t && re.test(t) && (!excludeRe || !excludeRe.test(t));
    });

  // Scan URL counts across top 50 data rows to reliably find the single-article link column
  const colUrlCounts = new Map<number, number>();
  for (let r = headerIdx + 1; r < Math.min(grid.length, headerIdx + 51); r += 1) {
    const row = grid[r] || [];
    for (let c = 0; c < row.length; c += 1) {
      const u = urlOf(grid, r, c);
      if (u && /docs\.google\.com|drive\.google\.com|\.docx/i.test(u)) {
        colUrlCounts.set(c, (colUrlCounts.get(c) ?? 0) + 1);
      }
    }
  }
  let bestUrlCol = -1;
  let bestUrlCount = 0;
  for (const [c, cnt] of colUrlCounts.entries()) {
    if (cnt > bestUrlCount) {
      bestUrlCount = cnt;
      bestUrlCol = c;
    }
  }

  // Start with auto-detected columns (falling back to DEFAULT_LANG_SHEET_COLS when headers are non-standard)
  let colBracket = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhBracketCol, 1);
  let colLine = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhLineCol, 2);
  let colZh = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhTitleCol, 3);
  let colEn = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogEnTitleCol, 4);
  let colTarget = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetTitleCol, 5);
  let colLink = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogDocLinkCol, 6);
  let colTargetCite = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetCiteCol, 7);
  let colTargetBracketCite = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetBracketCiteCol, 8);
  let colTargetSubtitleBand = -1;
  let colTargetVol4Dash = -1;
  let colTargetVol4Bracket = -1;
  let colTargetHymnCite = -1;

  const fZhBracket = findHdr(/中文.*括号|括号版摘自/i);
  const fZhLine = findHdr(/中文.*单独一行|单独一行的摘自|^单独一行摘自$/i);
  const fZhTitle = findHdr(/中文简体|中文标题|篇名|^中文$/i, /括号|单独/);
  const fEnTitle = findHdr(/^英语$|^英文$|英文标题|^english$/i, /摘自|括号|单独|from/i);
  const fTargetTitle = findHdr(/完整.*标题|标题（完整）|目标.*标题|^\S+标题/i, /中文|英文|英语|断行|完整剧/i);
  const fLinkHdr = findHdr(/网页版|单篇.*链接|文档链接|^链接$|link|docx/i);

  if (fZhBracket >= 0) colBracket = fZhBracket;
  if (fZhLine >= 0) colLine = fZhLine;
  if (fZhTitle >= 0) colZh = fZhTitle;
  if (fEnTitle >= 0) colEn = fEnTitle;
  if (fTargetTitle >= 0) colTarget = fTargetTitle;

  if (bestUrlCol >= 0 && bestUrlCount >= 2) {
    colLink = bestUrlCol;
  } else if (fLinkHdr >= 0) {
    colLink = fLinkHdr;
  }

  const fDashCite =
    findHdr(/破折号版/i, /中文|揭示敌基督/) >= 0
      ? findHdr(/破折号版/i, /中文|揭示敌基督/)
      : findHdr(/单独一行/i, /中文|^单独一行摘自$|揭示敌基督/i);
  const fFromCite = findHdr(/from\s*版|字幕带|诗歌lrc|lrc摘自/i, /中文/);
  const fBracketCite = findHdr(/括号版/i, /中文|揭示敌基督/);
  const fVol4Dash = findHdr(/揭示敌基督.*破折号|卷四.*破折号|(?:缩短|精简).*破折号/i, /中文|公式/);
  const fVol4Bracket = findHdr(/揭示敌基督.*括号|卷四.*括号|(?:缩短|精简).*括号/i, /中文|公式/);
  const fHymnCite = findHdr(/诗歌摘自/i, /精简|特殊/);

  if (fDashCite >= 0) colTargetCite = fDashCite;
  else if (colLink >= 0 && colLink + 1 < hdr.length && fBracketCite !== colLink + 1) colTargetCite = colLink + 1;

  if (fFromCite >= 0) colTargetSubtitleBand = fFromCite;
  if (fBracketCite >= 0) colTargetBracketCite = fBracketCite;
  else if (colLink >= 0 && colLink + 2 < hdr.length) colTargetBracketCite = colLink + 2;

  if (fVol4Dash >= 0) colTargetVol4Dash = fVol4Dash;
  if (fVol4Bracket >= 0) colTargetVol4Bracket = fVol4Bracket;
  if (fHymnCite >= 0) colTargetHymnCite = fHymnCite;

  let detectedZhBracket = fZhBracket >= 0;
  let detectedZhLine = fZhLine >= 0;
  const detectedZhTitle = fZhTitle >= 0;
  const detectedEnTitle = fEnTitle >= 0;
  const detectedTargetTitle = fTargetTitle >= 0;
  const detectedLink = (bestUrlCol >= 0 && bestUrlCount >= 2) || fLinkHdr >= 0;
  const detectedDashCite = fDashCite >= 0;
  const detectedBracketCite = fBracketCite >= 0;

  if (fZhBracket < 0 && fZhLine < 0) {
    for (let c = 0; c < Math.min(hdr.length, 6); c += 1) {
      let dashCnt = 0;
      let bracketCnt = 0;
      for (let r = headerIdx + 1; r < Math.min(grid.length, headerIdx + 15); r += 1) {
        const v = txt(grid, r, c);
        if (v.startsWith("——《")) dashCnt += 1;
        else if (/^[《（(]话/.test(v)) bracketCnt += 1;
      }
      if (dashCnt >= 2 && fZhLine < 0) {
        colLine = c;
        detectedZhLine = true;
      }
      if (bracketCnt >= 2 && fZhBracket < 0) {
        colBracket = c;
        detectedZhBracket = true;
      }
    }
  }

  // If no中文篇目 header was found (e.g. Vietnamese A=单行摘自, B=括号摘自 with no dedicated Chinese title col),
  // disable colZh (-1) so extractTitleFromZhCite(zhBracketCite) is used instead of reading the wrong column D!
  if (!detectedZhTitle && (detectedZhBracket || detectedZhLine)) {
    colZh = -1;
  }

  // Apply explicit cfg overrides ONLY when customized away from DEFAULT_LANG_SHEET_COLS (or when auto-detect missed)
  if (cfg) {
    const canApply = (val: string | undefined, defVal: string, wasDetected: boolean) => {
      if (!isExplicitCol(val)) return false;
      if (!wasDetected) return true;
      return val!.trim().toUpperCase() !== defVal.trim().toUpperCase();
    };

    if (canApply(cfg.catalogZhBracketCol, DEFAULT_LANG_SHEET_COLS.catalogZhBracketCol, detectedZhBracket)) {
      colBracket = colLetterToIndex(cfg.catalogZhBracketCol!, colBracket);
    } else if (isDisabledCol(cfg.catalogZhBracketCol)) colBracket = -1;

    if (canApply(cfg.catalogZhLineCol, DEFAULT_LANG_SHEET_COLS.catalogZhLineCol, detectedZhLine)) {
      colLine = colLetterToIndex(cfg.catalogZhLineCol!, colLine);
    } else if (isDisabledCol(cfg.catalogZhLineCol)) colLine = -1;

    if (canApply(cfg.catalogZhTitleCol, DEFAULT_LANG_SHEET_COLS.catalogZhTitleCol, detectedZhTitle || colZh < 0)) {
      colZh = colLetterToIndex(cfg.catalogZhTitleCol!, colZh);
    } else if (isDisabledCol(cfg.catalogZhTitleCol)) colZh = -1;

    if (canApply(cfg.catalogEnTitleCol, DEFAULT_LANG_SHEET_COLS.catalogEnTitleCol, detectedEnTitle)) {
      colEn = colLetterToIndex(cfg.catalogEnTitleCol!, colEn);
    } else if (isDisabledCol(cfg.catalogEnTitleCol)) colEn = -1;

    if (canApply(cfg.catalogTargetTitleCol, DEFAULT_LANG_SHEET_COLS.catalogTargetTitleCol, detectedTargetTitle)) {
      colTarget = colLetterToIndex(cfg.catalogTargetTitleCol!, colTarget);
    } else if (isDisabledCol(cfg.catalogTargetTitleCol)) colTarget = -1;

    if (canApply(cfg.catalogDocLinkCol, DEFAULT_LANG_SHEET_COLS.catalogDocLinkCol, detectedLink)) {
      colLink = colLetterToIndex(cfg.catalogDocLinkCol!, colLink);
    }
    if (canApply(cfg.catalogTargetCiteCol, DEFAULT_LANG_SHEET_COLS.catalogTargetCiteCol, detectedDashCite)) {
      colTargetCite = colLetterToIndex(cfg.catalogTargetCiteCol!, colTargetCite);
    }
    if (
      canApply(
        cfg.catalogTargetBracketCiteCol,
        DEFAULT_LANG_SHEET_COLS.catalogTargetBracketCiteCol,
        detectedBracketCite,
      )
    ) {
      colTargetBracketCite = colLetterToIndex(cfg.catalogTargetBracketCiteCol!, colTargetBracketCite);
    }
    if (isExplicitCol(cfg.catalogTargetSubtitleBandCiteCol)) {
      colTargetSubtitleBand = colLetterToIndex(cfg.catalogTargetSubtitleBandCiteCol!, colTargetSubtitleBand);
    }
    if (isExplicitCol(cfg.catalogTargetVol4ShortCiteCol)) {
      colTargetVol4Dash = colLetterToIndex(cfg.catalogTargetVol4ShortCiteCol!, colTargetVol4Dash);
    }
    if (isExplicitCol(cfg.catalogTargetVol4ShortBracketCiteCol)) {
      colTargetVol4Bracket = colLetterToIndex(cfg.catalogTargetVol4ShortBracketCiteCol!, colTargetVol4Bracket);
    }
    if (isExplicitCol(cfg.catalogTargetHymnCiteCol)) {
      colTargetHymnCite = colLetterToIndex(cfg.catalogTargetHymnCiteCol!, colTargetHymnCite);
    }
  }

  for (let r = headerIdx + 1; r < grid.length; r += 1) {
    const zhBracketCite = txt(grid, r, colBracket);
    const zhSubtitleCite = txt(grid, r, colLine);
    const zhTitle = txt(grid, r, colZh) || extractTitleFromZhCite(zhBracketCite || zhSubtitleCite);
    const enTitle = txt(grid, r, colEn);
    const targetTitle = txt(grid, r, colTarget);
    const docUrl = urlOf(grid, r, colLink);
    const targetCite = txt(grid, r, colTargetCite);
    const targetBracketCite = txt(grid, r, colTargetBracketCite);
    const targetSubtitleBandCite = txt(grid, r, colTargetSubtitleBand);
    const targetVol4ShortCite = txt(grid, r, colTargetVol4Dash);
    const targetVol4ShortBracketCite = txt(grid, r, colTargetVol4Bracket);
    const targetHymnCite = txt(grid, r, colTargetHymnCite);
    if (!zhTitle && !enTitle && !targetTitle) continue;
    entries.push({
      zhTitle,
      enTitle,
      targetTitle,
      docUrl,
      zhSubtitleCite,
      zhBracketCite,
      targetCite,
      ...(targetBracketCite ? { targetBracketCite } : {}),
      ...(targetSubtitleBandCite ? { targetSubtitleBandCite } : {}),
      ...(targetVol4ShortCite ? { targetVol4ShortCite } : {}),
      ...(targetVol4ShortBracketCite ? { targetVol4ShortBracketCite } : {}),
      ...(targetHymnCite ? { targetHymnCite } : {}),
    });
  }
  return entries;
}

export function parseBibleLibrarySheet(
  grid: RichSheetGrid,
  cfg?: Partial<PerLanguageSheetColumnConfig>,
): BibleEntry[] {
  const entries: BibleEntry[] = [];
  if (grid.length === 0) return entries;

  const m = { ...DEFAULT_LANG_SHEET_COLS, ...cfg };
  let startRow = Math.max(1, m.bibleHeaderRow || 2);
  let colRef = colLetterToIndex(m.bibleChapterCol, 1);
  let colZh = colLetterToIndex(m.bibleZhCol, 2);
  let colEn = colLetterToIndex(m.bibleEnCol, 3);
  let colTarget = colLetterToIndex(m.bibleTargetCol, 4);
  let colSource = optColIdx(m.bibleSourceCol, -1);

  // 1. Always auto-detect header row & columns first (excluding "目录" so "中文目录/英文目录" in A/B never shadow D/E)
  let detectedHeader = false;
  for (let r = 0; r < Math.min(grid.length, 5); r += 1) {
    const row = grid[r] || [];
    const fRef = row.findIndex((c) => {
      const t = (c?.text ?? "").trim();
      return /章节|chapter|verse/i.test(t) && !/目录/i.test(t);
    });
    const fZh = row.findIndex((c) => {
      const t = (c?.text ?? "").trim();
      return /中文经文|中文内容|^chinese$|^中文$|中文/i.test(t) && !/目录|备注|说明/i.test(t);
    });
    const fEn = row.findIndex((c) => {
      const t = (c?.text ?? "").trim();
      return /英文经文|英文内容|^english$|^英文$|英文/i.test(t) && !/目录|备注|说明/i.test(t);
    });

    if (fRef >= 0 || (fZh >= 0 && fEn >= 0)) {
      detectedHeader = true;
      startRow = r + 1;
      if (fRef >= 0) colRef = fRef;
      if (fZh >= 0) colZh = fZh;
      if (fEn >= 0) {
        colEn = fEn;
        const fTarget = row.findIndex((c, idx) => {
          if (idx <= fEn) return false;
          const t = (c?.text ?? "").trim();
          return t.length > 0 && !/目录|版本备注|圣经来源|版本来源|版本说明|^备注$|^说明$|修改原因/i.test(t);
        });
        colTarget = fTarget >= 0 ? fTarget : fEn + 1;
      }
      const fSrc = row.findIndex((c, idx) => {
        if (idx === colRef || idx === colZh || idx === colEn || idx === colTarget) return false;
        const t = (c?.text ?? "").trim();
        return /版本备注|圣经网或译者|译者翻译|圣经来源|版本来源|版本说明|^备注$/i.test(t);
      });
      if (fSrc >= 0) colSource = fSrc;
      break;
    }
  }

  // 2. Apply explicit cfg overrides ONLY when customized away from DEFAULT_LANG_SHEET_COLS (or when headerless)
  if (cfg && detectedHeader) {
    const isCustom = (val: string | undefined, defVal: string) =>
      Boolean(val && /^[A-Z]{1,2}$/i.test(val.trim()) && val.trim().toUpperCase() !== defVal.toUpperCase());
    if (cfg.bibleHeaderRow && cfg.bibleHeaderRow !== DEFAULT_LANG_SHEET_COLS.bibleHeaderRow) {
      startRow = Math.max(1, cfg.bibleHeaderRow);
    }
    if (isCustom(cfg.bibleChapterCol, DEFAULT_LANG_SHEET_COLS.bibleChapterCol)) {
      colRef = colLetterToIndex(cfg.bibleChapterCol!, colRef);
    }
    if (isCustom(cfg.bibleZhCol, DEFAULT_LANG_SHEET_COLS.bibleZhCol)) {
      colZh = colLetterToIndex(cfg.bibleZhCol!, colZh);
    }
    if (isCustom(cfg.bibleEnCol, DEFAULT_LANG_SHEET_COLS.bibleEnCol)) {
      colEn = colLetterToIndex(cfg.bibleEnCol!, colEn);
    }
    if (isCustom(cfg.bibleTargetCol, DEFAULT_LANG_SHEET_COLS.bibleTargetCol)) {
      colTarget = colLetterToIndex(cfg.bibleTargetCol!, colTarget);
    }
    if (cfg.bibleSourceCol && /^[A-Z]{1,2}$/i.test(cfg.bibleSourceCol.trim())) {
      colSource = colLetterToIndex(cfg.bibleSourceCol, colSource);
    }
  } else if (!cfg && !detectedHeader) {
    startRow = 1;
  }

  for (let r = startRow; r < grid.length; r += 1) {
    const chapterRef = txt(grid, r, colRef);
    const chinese = txt(grid, r, colZh);
    const english = txt(grid, r, colEn);
    const targetText = txt(grid, r, colTarget);
    const source = colSource >= 0 ? txt(grid, r, colSource) : "";
    if (!targetText || (!chapterRef && !english && !chinese)) continue;
    entries.push({ chapterRef, chinese, english, targetText, ...(source ? { source } : {}) });
  }
  return entries;
}

export function parseIdiomGlossarySheet(
  grid: RichSheetGrid,
  cfg?: Partial<PerLanguageSheetColumnConfig>,
): IdiomEntry[] {
  const entries: IdiomEntry[] = [];
  if (grid.length < 2) return entries;

  const m = { ...DEFAULT_LANG_SHEET_COLS, ...cfg };
  let startRow = Math.max(1, m.idiomHeaderRow || 1);
  let colZh = colLetterToIndex(m.idiomZhCol, 5);
  let colEnA = colLetterToIndex(m.idiomEn1Col, 6);
  let colEnB = colLetterToIndex(m.idiomEn2Col, 8);
  let colTarget = colLetterToIndex(m.idiomTargetCol, 9);

  const hasCustomIdiomCols = Boolean(
    cfg?.idiomZhCol &&
      /^[A-Z]{1,2}$/i.test(cfg.idiomZhCol.trim()) &&
      cfg.idiomZhCol.trim().toUpperCase() !== DEFAULT_LANG_SHEET_COLS.idiomZhCol.toUpperCase(),
  );
  const headerCheckText = txt(grid, Math.max(0, startRow - 1), colZh);
  if (!hasCustomIdiomCols && (!/中文|chinese/i.test(headerCheckText) || !cfg)) {
    for (let r = 0; r < Math.min(grid.length, 5); r += 1) {
      const row = grid[r] || [];
      const fZh = row.findIndex((c) => /中文|chinese/i.test(c.text));
      if (fZh >= 0) {
        startRow = r + 1;
        colZh = fZh;
        colEnA = fZh + 1;
        const fTarget = row.findIndex(
          (c, idx) =>
            idx > fZh + 1 && !/英文|english|一致|来源|日期|状态|备注/i.test(c.text) && c.text.trim().length > 0,
        );
        if (fTarget >= 0) {
          colTarget = fTarget;
          colEnB = Math.max(colEnA, fTarget - 1);
        }
        break;
      }
    }
  }

  const splitVariants = (s: string) =>
    s
      .split(/[\/／\n]+/)
      .map((x) => x.trim())
      .filter(Boolean);

  for (let r = startRow; r < grid.length; r += 1) {
    const zh = txt(grid, r, colZh);
    const en1 = txt(grid, r, colEnA);
    const en2 = txt(grid, r, colEnB);
    const targetText = txt(grid, r, colTarget);
    if (!targetText || (!zh && !en1 && !en2)) continue;
    entries.push({
      zhVariants: splitVariants(zh),
      enVariants: [...new Set([...splitVariants(en1), ...splitVariants(en2)])],
      targetText,
    });
  }
  return entries;
}

export function parseCommonTermsSheet(
  grid: RichSheetGrid,
  langName: string,
  cfg?: Partial<SharedSheetsConfig>,
): {
  godSaysText: string;
  citations: CitationPair[];
  fixedTerms: Map<string, string>;
} {
  let godSaysText = "";
  const citations: CitationPair[] = [];
  const fixedTerms = new Map<string, string>();
  if (grid.length === 0) return { godSaysText, citations, fixedTerms };

  const m = { ...DEFAULT_SHARED_SHEETS_CONFIG, ...cfg };
  let headerIdx = Math.max(0, (m.commonTermsHeaderRow || 1) - 1);
  let langCol = -1;
  for (let r = 0; r < Math.min(grid.length, 5); r += 1) {
    const c = findLangColumn(grid[r] || [], langName);
    if (c >= 0) {
      headerIdx = r;
      langCol = c;
      break;
    }
  }
  if (langCol < 0) langCol = 3;

  let colZh = colLetterToIndex(m.commonTermsZhCol, 0);
  let colEn = colLetterToIndex(m.commonTermsEnCol, 1);
  if (!cfg) {
    const hdr = grid[headerIdx] || [];
    const fZh = hdr.findIndex((c) => /中文|chinese/i.test(c.text));
    const fEn = hdr.findIndex((c) => /英文|english/i.test(c.text));
    if (fZh >= 0) colZh = fZh;
    if (fEn >= 0) colEn = fEn;
  }

  for (let r = headerIdx + 1; r < grid.length; r += 1) {
    const zh = txt(grid, r, colZh);
    const en = txt(grid, r, colEn);
    const target = txt(grid, r, langCol);
    if (!target) continue;

    const cleanZh = zh.replace(/[：:]$/u, "");
    if (cleanZh === "全能神说" || /^almighty god says:?$/i.test(en)) {
      godSaysText = target;
      continue;
    }

    const isVideoBracket = en.startsWith("(") || zh.startsWith("（") || zh.startsWith("(");
    const isSubtitleFrom =
      en.toLowerCase().startsWith("from ") || zh.startsWith("《") || zh.startsWith("——");

    if (isVideoBracket || isSubtitleFrom) {
      const prev = citations[citations.length - 1];
      if (isVideoBracket && prev && !prev.videoEffect) {
        prev.videoEffect = target;
      } else {
        citations.push({
          keyZh: zh,
          keyEn: en,
          subtitleBand: isSubtitleFrom ? target : "",
          videoEffect: isVideoBracket ? target : "",
        });
      }
    } else {
      if (zh) fixedTerms.set(zh, target);
      if (en) fixedTerms.set(en.toLowerCase(), target);
    }
  }

  return { godSaysText, citations, fixedTerms };
}
