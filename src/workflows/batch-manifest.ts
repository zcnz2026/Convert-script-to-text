import { BUILTIN_PUNCTUATION_RULES, normalizeLangKey } from "../catalog/lang-presets";
import { parseGoogleResourceUrl } from "../google/url-parser";
import { detectLanguageFromFileName } from "./batch-pairing";

export interface BatchManifestCell {
  text: string;
  url?: string;
}

export interface BatchManifestDraftItem {
  title: string;
  langName: string;
  onlineScriptUrl?: string;
  onlineBaseDocxUrl?: string;
  scriptLabel?: string;
  baseDocLabel?: string;
}

const HTTP_URL_IN_TEXT_RE = /https?:\/\/[^\s"'<>，。；、）)】\]]+/i;

/**
 * Extracts an HTTP(S) link from a rich cell (Google Smart Chip / Excel hyperlink `cell.url`,
 * or a plain URL pasted inside `cell.text`).
 */
export function extractCellUrl(cell: BatchManifestCell | undefined): string {
  if (!cell) return "";
  const direct = (cell.url ?? "").trim();
  if (/^https?:\/\//i.test(direct)) {
    return direct;
  }
  const m = HTTP_URL_IN_TEXT_RE.exec(cell.text ?? "");
  return m ? m[0].trim() : "";
}

function extractNonUrlLabel(cell: BatchManifestCell | undefined): string | undefined {
  if (!cell) return undefined;
  const cleaned = (cell.text ?? "")
    .replace(/https?:\/\/[^\s"'<>，。；、）)】\]]+/gi, "")
    .trim();
  return cleaned || undefined;
}

function resolveKnownLanguageName(rawText: string): string | undefined {
  const trimmed = (rawText ?? "").trim();
  if (!trimmed) return undefined;

  const key = normalizeLangKey(trimmed);
  for (const rule of BUILTIN_PUNCTUATION_RULES) {
    if (
      normalizeLangKey(rule.langName) === key ||
      normalizeLangKey(rule.langCode) === key ||
      rule.aliases.some((a) => normalizeLangKey(a) === key)
    ) {
      return rule.langName;
    }
  }

  return detectLanguageFromFileName(trimmed);
}

const HEADER_TITLE_RE = /标题|篇名|篇目|节目名|文章名|\btitle\b/i;
const HEADER_SCRIPT_RE = /剧本|表格|台词表|分行稿|\bscript\b|\bsheet\b/i;
const HEADER_DOC_RE = /底稿|文档|文稿|中英稿|\bdoc(?:x)?\b|\bmanuscript\b/i;
const HEADER_ZH_EN_DOC_PREFER_RE = /中英|双语|英文底稿|底稿链接|底稿文档|\bbase\s*doc/i;
const HEADER_ZH_ONLY_DOC_RE = /中文底稿|纯中文/i;
const HEADER_LANG_RE = /语种|语言|语系|目标语|\blang(?:uage)?\b/i;

interface ManifestColumnHints {
  headerRowIdx: number;
  headers: string[];
  titleCol: number;
  scriptCol: number;
  zhEnBaseDocCol: number;
  langCol: number;
}

function detectManifestColumns(rows: BatchManifestCell[][]): ManifestColumnHints {
  let headerRowIdx = -1;
  let bestScore = 0;

  const maxScan = Math.min(3, rows.length);
  for (let r = 0; r < maxScan; r += 1) {
    const row = rows[r] ?? [];
    const hasGoogleResourceLink = row.some((cell) => {
      const u = extractCellUrl(cell);
      return Boolean(u && parseGoogleResourceUrl(u));
    });
    if (hasGoogleResourceLink) continue;

    let score = 0;
    let nonEmptyCount = 0;
    for (const cell of row) {
      const txt = (cell?.text ?? "").trim();
      if (!txt) continue;
      nonEmptyCount += 1;
      if (
        HEADER_TITLE_RE.test(txt) ||
        HEADER_SCRIPT_RE.test(txt) ||
        HEADER_DOC_RE.test(txt) ||
        HEADER_LANG_RE.test(txt)
      ) {
        score += 1;
      }
    }

    if (score >= 2 || (score === 1 && nonEmptyCount >= 2 && bestScore === 0)) {
      if (score > bestScore) {
        bestScore = score;
        headerRowIdx = r;
      }
    }
  }

  if (headerRowIdx < 0) {
    return {
      headerRowIdx: -1,
      headers: [],
      titleCol: 0,
      scriptCol: 1,
      zhEnBaseDocCol: 2,
      langCol: -1,
    };
  }

  const headers = (rows[headerRowIdx] ?? []).map((c) => (c?.text ?? "").trim());
  const findHeaderIdx = (accept: RegExp, reject?: RegExp): number =>
    headers.findIndex((h) => Boolean(h && accept.test(h) && (!reject || !reject.test(h))));

  // Prefer explicit bilingual/link base doc column over Chinese-only draft (`台前文章中文底稿` vs `中英底稿链接`)
  let zhEnBaseDocCol = findHeaderIdx(HEADER_ZH_EN_DOC_PREFER_RE, /剧本|表格|\bscript\b|\bsheet\b/i);
  if (zhEnBaseDocCol < 0) {
    zhEnBaseDocCol = findHeaderIdx(
      HEADER_DOC_RE,
      new RegExp(`${HEADER_ZH_ONLY_DOC_RE.source}|剧本|表格|\\bscript\\b|\\bsheet\\b`, "i"),
    );
  }
  if (zhEnBaseDocCol < 0) {
    zhEnBaseDocCol = findHeaderIdx(HEADER_DOC_RE, /剧本|\bscript\b/i);
  }

  let scriptCol = findHeaderIdx(/剧本|台词表|分行稿|\bscript\b/i);
  if (scriptCol < 0) {
    scriptCol = headers.findIndex(
      (h, idx) => idx !== zhEnBaseDocCol && Boolean(h && HEADER_SCRIPT_RE.test(h) && !HEADER_DOC_RE.test(h)),
    );
  }

  let titleCol = headers.findIndex(
    (h, idx) =>
      idx !== scriptCol &&
      idx !== zhEnBaseDocCol &&
      Boolean(h && HEADER_TITLE_RE.test(h) && !/底稿|剧本|链接|url/i.test(h)),
  );
  if (titleCol < 0) {
    titleCol = headers.findIndex(
      (h, idx) => idx !== scriptCol && idx !== zhEnBaseDocCol && Boolean(h && HEADER_TITLE_RE.test(h)),
    );
  }

  const langCol = headers.findIndex(
    (h, idx) =>
      idx !== titleCol &&
      idx !== scriptCol &&
      idx !== zhEnBaseDocCol &&
      Boolean(h && HEADER_LANG_RE.test(h)),
  );

  const usedCols = new Set([titleCol, scriptCol, zhEnBaseDocCol, langCol].filter((c) => c >= 0));
  if (titleCol < 0 && !usedCols.has(0)) {
    titleCol = 0;
    usedCols.add(0);
  }
  if (scriptCol < 0 && !usedCols.has(1)) {
    scriptCol = 1;
    usedCols.add(1);
  }
  if (zhEnBaseDocCol < 0 && !usedCols.has(2)) {
    zhEnBaseDocCol = 2;
    usedCols.add(2);
  }

  return {
    headerRowIdx,
    headers,
    titleCol,
    scriptCol,
    zhEnBaseDocCol,
    langCol,
  };
}

/**
 * Parses a batch configuration sheet (`.xlsx`, `.csv`, or Google Sheet rich grid) into task drafts.
 * Default layout: Col A = 标题, Col B = 剧本表格链接, Col C = 底稿文档链接.
 * Also supports multi-column layouts with header rows and Google Smart Chips / cell hyperlinks.
 */
export function parseBatchManifestRows(
  rows: BatchManifestCell[][],
  defaultLangName: string,
): BatchManifestDraftItem[] {
  if (!rows || rows.length === 0) return [];

  const { headerRowIdx, headers, titleCol, scriptCol, zhEnBaseDocCol, langCol } =
    detectManifestColumns(rows);
  const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;
  const items: BatchManifestDraftItem[] = [];

  for (let r = startRow; r < rows.length; r += 1) {
    const row = rows[r] ?? [];
    if (row.length === 0) continue;

    let onlineScriptUrl: string | undefined;
    let scriptCell: BatchManifestCell | undefined;

    const checkSheetAt = (colIdx: number): boolean => {
      if (colIdx < 0 || colIdx >= row.length) return false;
      const cell = row[colIdx];
      const u = extractCellUrl(cell);
      if (!u) return false;
      const parsed = parseGoogleResourceUrl(u);
      if (parsed?.kind === "sheet") {
        onlineScriptUrl = u;
        scriptCell = cell;
        return true;
      }
      return false;
    };

    if (!checkSheetAt(scriptCol)) {
      for (let c = 0; c < row.length; c += 1) {
        if (c === scriptCol) continue;
        if (checkSheetAt(c)) break;
      }
    }

    let onlineBaseDocxUrl: string | undefined;
    let baseDocCell: BatchManifestCell | undefined;

    const isDocAt = (colIdx: number): string | undefined => {
      if (colIdx < 0 || colIdx >= row.length) return undefined;
      const u = extractCellUrl(row[colIdx]);
      if (!u) return undefined;
      return parseGoogleResourceUrl(u)?.kind === "doc" ? u : undefined;
    };

    const directDocUrl = isDocAt(zhEnBaseDocCol);
    if (directDocUrl) {
      onlineBaseDocxUrl = directDocUrl;
      baseDocCell = row[zhEnBaseDocCol];
    } else {
      const docCandidates: Array<{ colIdx: number; url: string; cell: BatchManifestCell }> = [];
      for (let c = 0; c < row.length; c += 1) {
        const u = isDocAt(c);
        if (u) {
          docCandidates.push({ colIdx: c, url: u, cell: row[c] });
        }
      }
      if (docCandidates.length > 0) {
        const preferred =
          docCandidates.find((d) => HEADER_ZH_EN_DOC_PREFER_RE.test(headers[d.colIdx] ?? "")) ??
          docCandidates.find((d) => !HEADER_ZH_ONLY_DOC_RE.test(headers[d.colIdx] ?? "")) ??
          docCandidates[0];
        onlineBaseDocxUrl = preferred.url;
        baseDocCell = preferred.cell;
      }
    }

    if (!onlineScriptUrl && !onlineBaseDocxUrl) {
      continue;
    }

    const scriptLabel = extractNonUrlLabel(scriptCell);
    const baseDocLabel = extractNonUrlLabel(baseDocCell);

    let titleFromCol = titleCol >= 0 && titleCol < row.length ? extractNonUrlLabel(row[titleCol]) : undefined;
    if (headerRowIdx < 0 && titleFromCol && /^\d{1,3}$/.test(titleFromCol)) {
      // If unheadered Col A is just a row sequence number (1, 2, 3...), prefer a non-link title cell or smart-chip label
      const altTextCell = row.find((cell, idx) => {
        if (idx === titleCol || cell === scriptCell || cell === baseDocCell) return false;
        const u = extractCellUrl(cell);
        if (u && parseGoogleResourceUrl(u)) return false;
        const lbl = extractNonUrlLabel(cell);
        return Boolean(lbl && !/^\d{1,3}$/.test(lbl) && !resolveKnownLanguageName(lbl));
      });
      titleFromCol = extractNonUrlLabel(altTextCell) || scriptLabel || baseDocLabel || titleFromCol;
    }

    const idx = items.length + 1;
    const title = titleFromCol || scriptLabel || baseDocLabel || `任务 #${idx}`;

    const langFromCol =
      langCol >= 0 && langCol < row.length
        ? resolveKnownLanguageName(row[langCol]?.text ?? "")
        : undefined;
    const langName =
      langFromCol ||
      detectLanguageFromFileName(scriptLabel || "") ||
      detectLanguageFromFileName(title) ||
      defaultLangName;

    items.push({
      title,
      langName,
      ...(onlineScriptUrl ? { onlineScriptUrl } : {}),
      ...(onlineBaseDocxUrl ? { onlineBaseDocxUrl } : {}),
      ...(scriptLabel ? { scriptLabel } : {}),
      ...(baseDocLabel ? { baseDocLabel } : {}),
    });
  }

  return items;
}
