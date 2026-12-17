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

  const hasExplicitCatalogCols = Boolean(
    cfg &&
      (cfg.catalogZhBracketCol !== undefined ||
        cfg.catalogZhLineCol !== undefined ||
        cfg.catalogDocLinkCol !== undefined ||
        cfg.catalogTargetCiteCol !== undefined ||
        cfg.catalogTargetBracketCiteCol !== undefined),
  );

  let headerIdx = Math.max(0, ((cfg?.catalogHeaderRow ?? DEFAULT_LANG_SHEET_COLS.catalogHeaderRow) || 1) - 1);
  let colBracket = -1;
  let colLine = -1;
  let colZh = -1;
  let colEn = -1;
  let colTarget = -1;
  let colLink = -1;
  let colTargetCite = -1;
  let colTargetBracketCite = -1;
  let colTargetSubtitleBand = -1;
  let colTargetVol4Dash = -1;
  let colTargetVol4Bracket = -1;
  let colTargetHymnCite = -1;

  if (hasExplicitCatalogCols && cfg) {
    // STRICT MODE: User explicitly specified columns for 摘自汇总 -> read ONLY the exact columns specified, NO auto-detect!
    headerIdx = Math.max(0, (cfg.catalogHeaderRow || 1) - 1);
    colBracket = isExplicitCol(cfg.catalogZhBracketCol) ? colLetterToIndex(cfg.catalogZhBracketCol!, -1) : -1;
    colLine = isExplicitCol(cfg.catalogZhLineCol) ? colLetterToIndex(cfg.catalogZhLineCol!, -1) : -1;
    colZh =
      isDisabledCol(cfg.catalogZhTitleCol) || !isExplicitCol(cfg.catalogZhTitleCol)
        ? -1
        : colLetterToIndex(cfg.catalogZhTitleCol!, -1);
    colEn =
      isDisabledCol(cfg.catalogEnTitleCol) || !isExplicitCol(cfg.catalogEnTitleCol)
        ? -1
        : colLetterToIndex(cfg.catalogEnTitleCol!, -1);
    colTarget =
      isDisabledCol(cfg.catalogTargetTitleCol) || !isExplicitCol(cfg.catalogTargetTitleCol)
        ? -1
        : colLetterToIndex(cfg.catalogTargetTitleCol!, -1);
    colLink = isExplicitCol(cfg.catalogDocLinkCol) ? colLetterToIndex(cfg.catalogDocLinkCol!, -1) : -1;
    colTargetCite = isExplicitCol(cfg.catalogTargetCiteCol) ? colLetterToIndex(cfg.catalogTargetCiteCol!, -1) : -1;
    colTargetBracketCite = isExplicitCol(cfg.catalogTargetBracketCiteCol)
      ? colLetterToIndex(cfg.catalogTargetBracketCiteCol!, -1)
      : -1;
    colTargetSubtitleBand = isExplicitCol(cfg.catalogTargetSubtitleBandCiteCol)
      ? colLetterToIndex(cfg.catalogTargetSubtitleBandCiteCol!, -1)
      : -1;
    colTargetVol4Dash = isExplicitCol(cfg.catalogTargetVol4ShortCiteCol)
      ? colLetterToIndex(cfg.catalogTargetVol4ShortCiteCol!, -1)
      : -1;
    colTargetVol4Bracket = isExplicitCol(cfg.catalogTargetVol4ShortBracketCiteCol)
      ? colLetterToIndex(cfg.catalogTargetVol4ShortBracketCiteCol!, -1)
      : -1;
    colTargetHymnCite = isExplicitCol(cfg.catalogTargetHymnCiteCol)
      ? colLetterToIndex(cfg.catalogTargetHymnCiteCol!, -1)
      : -1;
  } else {
    // FALLBACK MODE: User did NOT configure columns for this language -> auto-detect by header names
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

    colBracket = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhBracketCol, 1);
    colLine = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhLineCol, 2);
    colZh = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogZhTitleCol, 3);
    colEn = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogEnTitleCol, 4);
    colTarget = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetTitleCol, 5);
    colLink = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogDocLinkCol, 6);
    colTargetCite = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetCiteCol, 7);
    colTargetBracketCite = optColIdx(DEFAULT_LANG_SHEET_COLS.catalogTargetBracketCiteCol, 8);

    const fZhBracket = findHdr(/中文.*括号|括号版摘自/i);
    const fZhLine = findHdr(/中文.*单独一行|单独一行的摘自|^单独一行摘自$/i);
    const fZhTitle = findHdr(/中文简体|中文标题|篇名|^中文$/i, /括号|单独/);
    const fEnTitle = findHdr(/^英语$|^英文$|英文标题|^english$/i, /摘自|括号|单独|from/i);
    const fTargetTitle = findHdr(/完整.*标题|标题（完整）|目标.*标题|目录|^\S+标题/i, /中文|英文|英语|断行|完整剧|摘自/i);
    const fLinkHdr = findHdr(/网页版|单篇.*链接|文档链接|三语定稿|^链接$|link|docx/i);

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

    const colLooksChineseCite = (c: number): boolean => {
      if (c < 0) return false;
      if (c === colBracket || c === colLine || c === colZh || c === colLink) return true;
      let nonEmpty = 0;
      let cjkHits = 0;
      for (let r = headerIdx + 1; r < Math.min(grid.length, headerIdx + 25); r += 1) {
        const v = txt(grid, r, c);
        if (!v) continue;
        nonEmpty += 1;
        if (/[\u4e00-\u9fa5《》]/.test(v)) cjkHits += 1;
        if (nonEmpty >= 8) break;
      }
      return nonEmpty > 0 && cjkHits >= Math.ceil(nonEmpty * 0.5);
    };

    const findTargetCiteHdr = (re: RegExp, excludeRe?: RegExp): number => {
      for (let c = 0; c < hdr.length; c += 1) {
        if (c === colBracket || c === colLine || c === colZh || c === colEn || c === colLink) continue;
        const t = (hdr[c]?.text ?? "").trim();
        if (!t || !re.test(t) || (excludeRe && excludeRe.test(t))) continue;
        if (colLooksChineseCite(c)) continue;
        return c;
      }
      return -1;
    };

    const fDashCite =
      findTargetCiteHdr(/破折号版/i, /中文|揭示敌基督/) >= 0
        ? findTargetCiteHdr(/破折号版/i, /中文|揭示敌基督/)
        : findTargetCiteHdr(/单?独一行/i, /中文|^单独一行摘自$|^单独一行的摘自$|揭示敌基督/i);
    const fFromCite = findTargetCiteHdr(/from\s*版|字幕带|诗歌lrc|lrc摘自/i, /中文/);
    const fBracketCite = findTargetCiteHdr(/括号版/i, /中文|揭示敌基督/);
    const fVol4Dash = findTargetCiteHdr(/揭示敌基督.*破折号|卷四.*破折号|(?:缩短|精简).*破折号/i, /中文|公式/);
    const fVol4Bracket = findTargetCiteHdr(/揭示敌基督.*括号|卷四.*括号|(?:缩短|精简).*括号/i, /中文|公式/);
    const fHymnCite = findTargetCiteHdr(/诗歌摘自/i, /精简|特殊/);

    if (fDashCite >= 0) colTargetCite = fDashCite;
    else if (colLink >= 0 && colLink + 1 < hdr.length && fBracketCite !== colLink + 1 && !colLooksChineseCite(colLink + 1)) {
      colTargetCite = colLink + 1;
    }

    if (fFromCite >= 0) colTargetSubtitleBand = fFromCite;
    if (fBracketCite >= 0) colTargetBracketCite = fBracketCite;
    else if (colLink >= 0 && colLink + 2 < hdr.length && !colLooksChineseCite(colLink + 2)) {
      colTargetBracketCite = colLink + 2;
    }

    if (fVol4Dash >= 0) colTargetVol4Dash = fVol4Dash;
    if (fVol4Bracket >= 0) colTargetVol4Bracket = fVol4Bracket;
    if (fHymnCite >= 0) colTargetHymnCite = fHymnCite;

    let detectedZhBracket = fZhBracket >= 0;
    let detectedZhLine = fZhLine >= 0;
    const detectedZhTitle = fZhTitle >= 0;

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

    if (!detectedZhTitle && (detectedZhBracket || detectedZhLine)) {
      colZh = -1;
    }
  }

  let activeSectionParent: ArticleCatalogEntry | null = null;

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
    if (!zhTitle && !enTitle && !targetTitle) {
      activeSectionParent = null;
      continue;
    }

    const hasOwnBookCite = zhBracketCite.includes("《") || zhSubtitleCite.includes("《");
    const hasOwnTargetCite = Boolean(targetCite || targetBracketCite);

    const entry: ArticleCatalogEntry = {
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
    };

    // Group excerpt sub-documents (e.g. 选段1-9 .. 选段79-95 with docUrl & empty citation cols)
    // under their unified parent section row (e.g. 《话・卷三　末世基督座谈纪要・第三部分》 where docUrl is empty)
    if (!docUrl && hasOwnBookCite && hasOwnTargetCite) {
      entry.childDocUrls = [];
      activeSectionParent = entry;
    } else if (activeSectionParent && docUrl && (!hasOwnBookCite || !hasOwnTargetCite)) {
      activeSectionParent.childDocUrls = activeSectionParent.childDocUrls ?? [];
      if (!activeSectionParent.childDocUrls.includes(docUrl)) {
        activeSectionParent.childDocUrls.push(docUrl);
      }
      if (!entry.targetCite && activeSectionParent.targetCite) {
        entry.targetCite = activeSectionParent.targetCite;
      }
      if (!entry.targetBracketCite && activeSectionParent.targetBracketCite) {
        entry.targetBracketCite = activeSectionParent.targetBracketCite;
      }
    } else {
      activeSectionParent = null;
    }

    entries.push(entry);
  }
  return entries;
}

export function parseBibleLibrarySheet(
  grid: RichSheetGrid,
  cfg?: Partial<PerLanguageSheetColumnConfig>,
): BibleEntry[] {
  const entries: BibleEntry[] = [];
  if (grid.length === 0) return entries;

  const hasExplicitBibleCols = Boolean(
    cfg &&
      (cfg.bibleChapterCol !== undefined ||
        cfg.bibleZhCol !== undefined ||
        cfg.bibleEnCol !== undefined ||
        cfg.bibleTargetCol !== undefined),
  );

  const m = { ...DEFAULT_LANG_SHEET_COLS, ...cfg };
  let startRow = Math.max(1, m.bibleHeaderRow || 2);
  let colRef = colLetterToIndex(m.bibleChapterCol, 1);
  let colZh = colLetterToIndex(m.bibleZhCol, 2);
  let colEn = colLetterToIndex(m.bibleEnCol, 3);
  let colTarget = colLetterToIndex(m.bibleTargetCol, 4);
  let colSource = optColIdx(m.bibleSourceCol, -1);

  if (!hasExplicitBibleCols) {
    // Only auto-detect header row & columns when user did NOT specify 基督教圣经 columns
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
          const hasDataInNextCol = grid.slice(r + 1, Math.min(grid.length, r + 8)).some((dr) => Boolean((dr?.[fEn + 1]?.text ?? "").trim()));
          colTarget = fTarget >= 0 ? fTarget : hasDataInNextCol ? fEn + 1 : fEn;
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
    if (!detectedHeader) startRow = 1;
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

  const hasExplicitIdiomCols = Boolean(
    cfg && (cfg.idiomZhCol !== undefined || cfg.idiomTargetCol !== undefined),
  );
  if (!hasExplicitIdiomCols) {
    const headerCheckText = txt(grid, Math.max(0, startRow - 1), colZh);
    if (!/中文|chinese/i.test(headerCheckText)) {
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
