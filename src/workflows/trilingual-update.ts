import type { LanguageCatalog } from "../catalog/catalog-types";
import { resolvePunctuationRule } from "../catalog/lang-presets";
import { stripEnglishPluralMarkers } from "../catalog/local-en-html-library";
import type { LanguageSpecialRuleProfile } from "../catalog/special-rules";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import {
  classifyDocxRow,
  type DocxCell,
  type DocxRun,
  type DocxStyledSegment,
  type DocxTableRow,
  type RichDocxDocument,
  extractStyledSegmentsFromRow,
  getRowCommentTexts,
  isBlueColor,
  isRedColor,
} from "../docx/docx-model";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import { normalizeBlockInnerQuotes, stripOuterDoubleQuotes } from "../engine/punctuation";
import { findArticleInCatalog, normMatchKey } from "../engine/text-matcher";
import {
  alignParagraphToScriptRows,
  applyArticleTypographyRules,
  cellHasBlueStyle,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  getSafePeriodChar,
  hasIgnoredGreenStyle,
  isIgnorableScriptRow,
  isRtlLanguage,
  joinTargetParts,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnLineInCatalog,
  lookupHymnTitleInCatalog,
  similarityScore,
} from "./shared-helpers";
import type {
  TrilingualUpdateInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

function findMatchingBaseRow(
  zh: string,
  en: string,
  baseRows: DocxTableRow[],
  startIdx: number,
): { rowIdx: number; score: number } {
  let bestIdx = -1;
  let bestScore = 0;
  const end = Math.min(baseRows.length, startIdx + 12);
  for (let i = Math.max(0, startIdx - 3); i < end; i += 1) {
    const bZh = baseRows[i]?.cells[0]?.text ?? "";
    const bEn = baseRows[i]?.cells[1]?.text ?? "";
    const s = Math.max(similarityScore(zh, bZh), similarityScore(en, bEn));
    if (s > bestScore) {
      bestScore = s;
      bestIdx = i;
    }
  }
  return { rowIdx: bestIdx, score: bestScore };
}

function isScriptureBarrierRow(r: ExtendedScriptRow): boolean {
  const zh = (r.chinese || "").trim();
  const en = (r.english || "").trim();
  const tgt = (r.targetLanguage || "").trim();
  const ch = (r.character || "").trim();
  const cat = `${r.filterCategory || ""} ${r.needExtract || ""}`;
  if (/no\s*need\s*to\s*translate|无需翻译|不用翻|不翻/i.test(tgt)) return true;
  const hasTranslatedDialogue = Boolean(tgt && !/^(?:——|—|–|-|\()/.test(tgt));
  if (!hasTranslatedDialogue && /神的话|神话|经文|诗歌|摘自|卷[一二三四五六七八九十\d]|Vol\.\s*\d|《话/i.test(cat)) return true;
  if (/^(?:朗诵|画外音.*神话|God['’]?s\s*Words?)/i.test(ch)) return true;
  if (
    /^(?:全能神说|神说|主耶稣说)[：:]/.test(zh) ||
    /^(?:Almighty God says|God says|The Lord Jesus says):/i.test(en) ||
    /^——?\s*《话/.test(zh) ||
    /^(?:—|–|-)?\s*(?:from\s+)?The Word,\s*Vol\./i.test(en) ||
    (!hasTranslatedDialogue && /《话[・·]卷/.test(`${zh} ${en}`))
  ) {
    return true;
  }
  return false;
}

interface DialogueAnchor {
  zh: string;
  en: string;
}

function getRowFirstDialogueAnchor(row: DocxTableRow | undefined): DialogueAnchor | undefined {
  if (!row) return undefined;
  const sem = classifyDocxRow(row);
  if (sem === "dialogue") {
    const zh = (row.cells[0]?.text ?? "").trim();
    const en = (row.cells[1]?.text ?? "").trim();
    if (zh || en) return { zh, en };
    return undefined;
  }
  if (sem === "mixed_god_words") {
    const segs = extractStyledSegmentsFromRow(row);
    let zhAcc = "";
    let enAcc = "";
    for (const s of segs) {
      if (s.kind === "god_words_block") break;
      if (s.kind === "dialogue" || s.kind === "blue_idiom") {
        zhAcc += s.zhText;
        if (s.enText) enAcc += (enAcc ? " " : "") + s.enText;
      }
    }
    if (zhAcc.trim() || enAcc.trim()) return { zh: zhAcc.trim(), en: enAcc.trim() };
  }
  return undefined;
}

function findNextRowAnchor(
  rows: DocxTableRow[],
  fromRowIdx: number,
): { hasScriptureBeforeAnchor: boolean; anchor?: DialogueAnchor } {
  let sawScripture = false;
  for (let k = fromRowIdx; k < rows.length; k += 1) {
    const r = rows[k];
    const sem = classifyDocxRow(r);
    if (!r.cells.some((c) => c.text.trim())) continue;
    if (sem === "dialogue") {
      return { hasScriptureBeforeAnchor: sawScripture, anchor: getRowFirstDialogueAnchor(r) };
    }
    if (sem === "mixed_god_words") {
      const segs = extractStyledSegmentsFromRow(r);
      if (segs[0]?.kind === "god_words_block") sawScripture = true;
      const anc = getRowFirstDialogueAnchor(r);
      if (anc) return { hasScriptureBeforeAnchor: sawScripture, anchor: anc };
      sawScripture = true;
    } else if (
      sem === "god_words" ||
      sem === "citation" ||
      sem === "bible" ||
      sem === "hymn_title" ||
      sem === "hymn_lyrics"
    ) {
      sawScripture = true;
    }
  }
  return { hasScriptureBeforeAnchor: sawScripture };
}

function rowMatchesNextAnchorOpening(row: ExtendedScriptRow, anchor: DialogueAnchor): boolean {
  const rZh = normMatchKey(row.chinese || "");
  const rEn = normMatchKey(row.english || "");
  const aZh = normMatchKey(anchor.zh || "");
  const aEn = normMatchKey(anchor.en || "");
  if (rZh.length >= 4 && aZh.length >= 4) {
    const probeLen = Math.min(10, rZh.length, aZh.length);
    if (aZh.slice(0, probeLen + 3).includes(rZh.slice(0, probeLen))) return true;
  }
  if (rEn.length >= 8 && aEn.length >= 8) {
    const probeLen = Math.min(18, rEn.length, aEn.length);
    if (aEn.slice(0, probeLen + 6).includes(rEn.slice(0, probeLen))) return true;
  }
  const firstSentZh = (anchor.zh || "").split(/[。！？!?]/)[0] ?? "";
  const firstSentEn = (anchor.en || "").split(/[.!?]/)[0] ?? "";
  if (rZh.length >= 5 && firstSentZh.length >= 5 && similarityScore(row.chinese, firstSentZh) >= 0.68) {
    return true;
  }
  if (rEn.length >= 10 && firstSentEn.length >= 10 && similarityScore(row.english, firstSentEn) >= 0.68) {
    return true;
  }
  return false;
}

/**
 * Barrier-bounded dialogue span alignment for Mode B:
 * Captures ALL human dialogue script rows from `cursor` up to the next scripture barrier
 * or the opening sentence of `nextAnchor`, so first-sentence rewrites, mid-paragraph insertions,
 * and end-of-paragraph additions are 100% preserved and never cross a scripture gap!
 */
const ZH_INNER_QUOTE_RULE = {
  langCode: "zh",
  langName: "中文",
  aliases: ["中文"],
  doubleOpen: "“",
  doubleClose: "”",
  singleOpen: "‘",
  singleClose: "’",
  tertiaryOpen: "“",
  tertiaryClose: "”",
  apostrophe: "’",
  ellipsis: "……",
  commaInsideQuote: true,
  periodMode: "inside" as const,
  bibleCitationMode: "same_as_english" as const,
  singleCitationRowOnly: false,
};

const EN_CURLY_QUOTE_RULE = {
  ...ZH_INNER_QUOTE_RULE,
  langCode: "en",
  langName: "英文",
  aliases: ["英文"],
  ellipsis: "…",
};

function sameTextModuloWhitespace(a: string, b: string): boolean {
  return (a || "").trim().replace(/\s+/g, " ") === (b || "").trim().replace(/\s+/g, " ");
}

/**
 * Normalizes ASCII straight quotes and apostrophes from Excel script English columns
 * into typographic curly quotes (“...”, ‘...’) and apostrophes (weren’t, parents’).
 */
export function normalizeEnglishProseQuotes(raw: string): string {
  if (!raw) return raw;
  const sentinel = "\uE001";
  let s = stripEnglishPluralMarkers(raw)
    .replace(/([\p{L}\p{N}])['ʼ]([\p{L}\p{N}])/gu, `$1${sentinel}$2`)
    .replace(/([sS])'(?=[\s,.;:!?)”"\]]|$)/g, `$1${sentinel}`);
  let dOpen = true;
  s = s.replace(/"/g, () => {
    const q = dOpen ? "“" : "”";
    dOpen = !dOpen;
    return q;
  });
  if (s.includes("'")) {
    let sOpen = true;
    s = s.replace(/'/g, () => {
      const q = sOpen ? "‘" : "’";
      sOpen = !sOpen;
      return q;
    });
  }
  return s.split(sentinel).join("’");
}

function advanceScriptCursorPastScripture(
  scriptRows: ExtendedScriptRow[],
  cursor: number,
  bodyZh = "",
  bodyEn = "",
): number {
  if (scriptRows.length === 0 || cursor >= scriptRows.length) return cursor;
  const normBodyZh = normMatchKey(bodyZh);
  const normBodyEn = normMatchKey(bodyEn);
  let j = cursor;
  const maxScan = Math.min(scriptRows.length, cursor + 32);
  let sawAnyScripture = false;

  while (j < maxScan) {
    const r = scriptRows[j];
    if (isScriptureBarrierRow(r)) {
      sawAnyScripture = true;
      j += 1;
      continue;
    }
    const rawZh = (r.chinese || "").trim();
    const rawEn = (r.english || "").trim();
    if (/^(?:——|—|–|-|\()?\s*《(?:话|神)|^(?:—|–|-|\()?\s*(?:from\s+)?The Word,\s*Vol\./i.test(`${rawZh}\n${rawEn}`)) {
      sawAnyScripture = true;
      j += 1;
      continue;
    }
    const rZh = normMatchKey(rawZh.replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, ""));
    const rEn = normMatchKey(rawEn.replace(/^(?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*/i, ""));
    const matchesBodyZh =
      normBodyZh.length >= 6 &&
      rZh.length >= 4 &&
      normBodyZh.includes(rZh.slice(0, Math.min(10, rZh.length))) &&
      normBodyZh.includes(rZh.slice(-Math.min(8, rZh.length)));
    const matchesBodyEn =
      normBodyEn.length >= 12 &&
      rEn.length >= 8 &&
      normBodyEn.includes(rEn.slice(0, Math.min(16, rEn.length))) &&
      normBodyEn.includes(rEn.slice(-Math.min(12, rEn.length)));
    if (matchesBodyZh || matchesBodyEn) {
      sawAnyScripture = true;
      j += 1;
      continue;
    }
    if (sawAnyScripture) break;
    // Allow looking 1 row ahead only if current row is empty/header
    if (!rZh && !rEn) {
      j += 1;
      continue;
    }
    break;
  }
  return sawAnyScripture ? j : cursor;
}

function alignBoundedDialogueSpan(
  origZh: string,
  origEn: string,
  scriptRows: ExtendedScriptRow[],
  cursor: number,
  opts: {
    hasScriptureImmediatelyAfter: boolean;
    nextAnchor?: DialogueAnchor;
    nextScriptureBody?: { zh?: string; en?: string };
  },
): { rows: ExtendedScriptRow[]; nextCursor: number } {
  if (scriptRows.length === 0) return { rows: [], nextCursor: cursor };

  // Advance past any scripture barrier rows sitting right at `cursor`
  let start = cursor;
  while (start < scriptRows.length && isScriptureBarrierRow(scriptRows[start])) {
    start += 1;
  }
  if (start >= scriptRows.length) return { rows: [], nextCursor: cursor };

  // Verify `start` isn't lagging behind a stale row by checking if `origZh`/`origEn` clearly starts 1-2 rows ahead
  // ONLY if `scriptRows[start]` belongs to a previous already-emitted title/author header
  if (start === 0 && scriptRows.length > 1) {
    const firstIsHeader = /^(?:1\.0|0\.0|title|标题)/i.test(`${scriptRows[0].line} ${scriptRows[0].character}`);
    if (firstIsHeader && !normMatchKey(origZh).includes(normMatchKey(scriptRows[0].chinese).slice(0, 6))) {
      start += 1;
    }
  }

  const collected: ExtendedScriptRow[] = [];
  let j = start;
  const origZhKey = normMatchKey(origZh);
  const nextGodZhKey = normMatchKey(opts.nextScriptureBody?.zh || "");
  const nextGodEnKey = normMatchKey(opts.nextScriptureBody?.en || "");

  while (j < scriptRows.length) {
    const r = scriptRows[j];
    if (isScriptureBarrierRow(r)) {
      break;
    }
    // Barrier check against immediately following inline God's words body (even when translator translated a truncated quote in the script!)
    if (nextGodZhKey.length >= 8 || nextGodEnKey.length >= 16) {
      const strippedRZh = normMatchKey(
        (r.chinese || "").replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, ""),
      );
      const strippedREn = normMatchKey(
        (r.english || "").replace(/^(?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*/i, ""),
      );
      const isDirectGodRowZh =
        nextGodZhKey.length >= 8 &&
        strippedRZh.length >= 6 &&
        nextGodZhKey.startsWith(strippedRZh.slice(0, Math.min(12, strippedRZh.length)));
      const isDirectGodRowEn =
        nextGodEnKey.length >= 16 &&
        strippedREn.length >= 10 &&
        nextGodEnKey.startsWith(strippedREn.slice(0, Math.min(20, strippedREn.length)));
      if (isDirectGodRowZh || isDirectGodRowEn) {
        break;
      }
    }
    // Guard before pushing first row: if `r` already matches `nextAnchor` opening while sharing near-zero similarity with `origZh`, do NOT swallow `nextAnchor`!
    if (
      collected.length === 0 &&
      opts.nextAnchor &&
      origZhKey.length >= 4 &&
      rowMatchesNextAnchorOpening(r, opts.nextAnchor) &&
      similarityScore(r.chinese, origZh) < 0.25 &&
      similarityScore(r.english, origEn) < 0.25
    ) {
      break;
    }
    if (collected.length > 0 && opts.nextAnchor) {
      const curZhKey = normMatchKey(collected.map((x) => x.chinese).join(""));
      const readyToCheckNext =
        opts.hasScriptureImmediatelyAfter || origZhKey.length < 16 || curZhKey.length >= origZhKey.length * 0.35;
      if (readyToCheckNext) {
        if (rowMatchesNextAnchorOpening(r, opts.nextAnchor)) {
          break;
        }
        // Distinguish rewritten first sentence of `nextAnchor` (e.g. L=35.0 rewritten while L=36.0 belongs to nextAnchor body)
        // from an appended tail sentence of current paragraph (where L=35.0 right after L=34.5 matches nextAnchor's opening!)
        const prevRowZhKey = normMatchKey(collected[collected.length - 1]?.chinese || "");
        const justFinishedOrigClosing =
          prevRowZhKey.length >= 4 &&
          origZhKey.length >= 8 &&
          origZhKey.endsWith(prevRowZhKey.slice(-Math.min(8, prevRowZhKey.length)));
        if (justFinishedOrigClosing && j + 1 < scriptRows.length) {
          const rNext = scriptRows[j + 1];
          const rNextZh = normMatchKey(rNext.chinese || "");
          const aZh = normMatchKey(opts.nextAnchor.zh || "");
          const nextPosInAnchor = rNextZh.length >= 4 && aZh.length >= 6 ? aZh.indexOf(rNextZh.slice(0, Math.min(8, rNextZh.length))) : -1;
          if (nextPosInAnchor >= 4) {
            // `rNext` is sentence #2 of `nextAnchor`, so `r` IS the rewritten sentence #1 of `nextAnchor`!
            break;
          }
        }
      }
    }
    collected.push(r);
    j += 1;

    // Safety cap if neither scripture barrier nor nextAnchor matched (e.g. missing anchor in malformed doc)
    if (!opts.hasScriptureImmediatelyAfter && !opts.nextAnchor && origZhKey.length > 12) {
      const accLen = normMatchKey(collected.map((x) => x.chinese).join("")).length;
      if (accLen > origZhKey.length * 2.5 + 80) break;
    }
  }

  if (collected.length === 0) {
    return { rows: [], nextCursor: cursor };
  }

  // Sanity guard: if paragraph shares near-zero similarity with collected rows, fall back to alignParagraphToScriptRows instead of swallowing unrelated dialogue
  const joinedZh = collected.map((r) => r.chinese).join("");
  const joinedEn = collected.map((r) => r.english).join(" ");
  const sim = Math.max(similarityScore(joinedZh, origZh), similarityScore(joinedEn, origEn));
  if (origZhKey.length >= 4 && sim < 0.22) {
    const nonScriptureSlice = scriptRows.slice(start).filter((r) => !isScriptureBarrierRow(r));
    const fb = alignParagraphToScriptRows(origZh, origEn, nonScriptureSlice, 0);
    if (fb.span.rows.length > 0) {
      const lastRow = fb.span.rows[fb.span.rows.length - 1];
      const realIdx = scriptRows.indexOf(lastRow);
      return { rows: fb.span.rows, nextCursor: realIdx >= 0 ? realIdx + 1 : j };
    }
    return { rows: [], nextCursor: cursor };
  }

  return { rows: collected, nextCursor: j };
}

function cloneCellRuns(cell: DocxCell | undefined): DocxRun[] {
  if (!cell) return [];
  const out: DocxRun[] = [];
  for (let pi = 0; pi < cell.paragraphs.length; pi += 1) {
    if (pi > 0 && out.length > 0) {
      out[out.length - 1] = { ...out[out.length - 1], text: `${out[out.length - 1].text}\n` };
    }
    for (const r of cell.paragraphs[pi].runs) {
      if (!r.text) continue;
      out.push({ ...r });
    }
  }
  return out;
}

/**
 * Replaces updated black narration groups AND/OR updated blue-bold canonical God's words
 * in `col0` (Chinese) or `col1` (English) while preserving 100% of untouched runs, quotes, 10.5pt citations, and fonts!
 */
function replaceNarrationGroupsInSourceCell(
  cell: DocxCell | undefined,
  updatedGroups: Map<number, string>,
  updatedGodBodies: Map<number, string>,
  defaultFont: string,
  bodySz: number,
  citeSz: number,
  isEnglishCol: boolean,
  updatedCitations: Map<number, string> = new Map(),
): { text: string; runs: DocxRun[] } | undefined {
  if (!cell || (updatedGroups.size === 0 && updatedGodBodies.size === 0 && updatedCitations.size === 0)) return undefined;
  const origRuns = cloneCellRuns(cell);
  if (origRuns.length === 0) return undefined;

  const isCoreBoldRun = (r: DocxRun): boolean =>
    Boolean((isBlueColor(r.color) || isRedColor(r.color)) && r.bold);
  const isSmallCiteRun = (r: DocxRun): boolean =>
    Boolean((isBlueColor(r.color) || isRedColor(r.color)) && !r.bold && r.szHalfPt !== undefined && r.szHalfPt <= 22);

  // Assign cluster IDs (0, 1, 2...) to each distinct scripture quote block so back-to-back quotes stay separate
  // while mid-quote `……` / `(是。)` / `(Yes.)` stay inside the same quote cluster!
  const runClusterId = new Array<number>(origRuns.length).fill(-1);
  let nextClusterId = 0;

  for (let i = 0; i < origRuns.length; i += 1) {
    if (runClusterId[i] >= 0 || !isCoreBoldRun(origRuns[i])) continue;
    const cid = nextClusterId++;
    runClusterId[i] = cid;

    // Expand left to include immediate blue opening quote `“` / `《` and optional blue speaker prefix `全能神说：` / `God says: `
    let l = i - 1;
    while (l >= 0 && runClusterId[l] < 0 && (isBlueColor(origRuns[l].color) || isRedColor(origRuns[l].color))) {
      if (isSmallCiteRun(origRuns[l])) break;
      // Stop if `origRuns[l]` already contains a closing quote from a preceding block
      if (/[”»》]/.test(origRuns[l].text) && !/[“«《]/.test(origRuns[l].text)) break;
      runClusterId[l] = cid;
      l -= 1;
    }

    // Expand right across mid-quote bridges (`……`, `(是。)`, `(Yes.)`) and closing quote + 10.5pt citation + trailing period
    let k = i + 1;
    let sawCloseOrCite = false;
    while (k < origRuns.length) {
      const rk = origRuns[k];
      const rkBlue = isBlueColor(rk.color) || isRedColor(rk.color);

      // Bridge mid-quote non-bold ellipsis / congregation response / embedded Bible ref when followed by more bold runs of the SAME quote
      if (
        !sawCloseOrCite &&
        k + 1 < origRuns.length &&
        isCoreBoldRun(origRuns[k + 1]) &&
        !/[”»》]/u.test(rk.text) &&
        (rkBlue || /^(?:[\s\u00A0]+|\.{2,6}|…+|……|[（(][^()（）\n]{1,180}[)）])$/u.test(rk.text))
      ) {
        runClusterId[k] = cid;
        runClusterId[k + 1] = cid;
        k += 2;
        continue;
      }

      if (isCoreBoldRun(rk) && !sawCloseOrCite) {
        runClusterId[k] = cid;
        k += 1;
        continue;
      }

      if (rkBlue && !rk.bold) {
        const rkIsCite = isSmallCiteRun(rk);
        // Any 10.5pt citation run(s) (`《话・卷...》` or multi-run `(The Word... (`, `18`, `))`) after closing quote belong to THIS cluster!
        if (rkIsCite) {
          runClusterId[k] = cid;
          sawCloseOrCite = true;
          k += 1;
          continue;
        }
        // If we already passed the closing quote/citation and hit a NEW 12pt opening quote or speaker prefix, stop!
        if (sawCloseOrCite && (/[“«《]/.test(rk.text) || /[:：]\s*$/.test(rk.text))) {
          break;
        }
        runClusterId[k] = cid;
        if (/[”»》]/.test(rk.text)) {
          sawCloseOrCite = true;
        }
        k += 1;
        continue;
      }

      if (
        /^[\s\u00A0]+$/.test(rk.text) &&
        k + 1 < origRuns.length &&
        !sawCloseOrCite &&
        (isBlueColor(origRuns[k + 1].color) || isRedColor(origRuns[k + 1].color)) &&
        !isCoreBoldRun(origRuns[k + 1])
      ) {
        runClusterId[k] = cid;
        k += 1;
        continue;
      }

      break;
    }
    i = k - 1;
  }

  const outRuns: DocxRun[] = [];
  let narGroupIdx = 0;
  let idx = 0;
  if (runClusterId[0] >= 0) {
    if (updatedGroups.has(0) && updatedGroups.get(0)!.trim()) {
      const leadTxt = updatedGroups.get(0)!.trim();
      outRuns.push({
        text: isEnglishCol ? `${leadTxt} ` : leadTxt,
        bold: false,
        szHalfPt: bodySz,
        font: defaultFont,
      });
    }
    narGroupIdx = 1;
  }

  while (idx < origRuns.length) {
    const cid = runClusterId[idx];
    if (cid >= 0) {
      const clusterRuns: DocxRun[] = [];
      while (idx < origRuns.length && runClusterId[idx] === cid) {
        clusterRuns.push(origRuns[idx]);
        idx += 1;
      }
      if (updatedGodBodies.has(cid) || updatedCitations.has(cid)) {
        const firstBold = clusterRuns.findIndex((r) => Boolean(r.bold));
        let lastBold = -1;
        for (let bi = clusterRuns.length - 1; bi >= 0; bi -= 1) {
          if (clusterRuns[bi].bold) {
            lastBold = bi;
            break;
          }
        }
        if (firstBold >= 0 && lastBold >= firstBold) {
          for (let pre = 0; pre < firstBold; pre += 1) {
            outRuns.push({ ...clusterRuns[pre] });
          }
          const suffixRuns = clusterRuns.slice(lastBold + 1);
          if (updatedGodBodies.has(cid)) {
            let newBody = updatedGodBodies.get(cid)!;
            // Preserve trailing period style (inside vs after citation) matching original cluster
            const suffixText = suffixRuns.map((r) => r.text).join("");
            const hasCiteInSuffix = /\(|《/.test(suffixText);
            if (isEnglishCol && hasCiteInSuffix && /(?<!\.)\.$/.test(newBody)) {
              newBody = newBody.slice(0, -1).trim();
            } else if (!isEnglishCol && !/[。！？!?》”’']$/.test(newBody)) {
              const oldCoreText = clusterRuns.slice(firstBold, lastBold + 1).map((r) => r.text).join("").trim();
              if (oldCoreText.endsWith("。")) newBody = `${newBody}。`;
            }
            pushStyledScriptureBodyRuns(outRuns, newBody, bodySz, citeSz, defaultFont, !isEnglishCol);
          } else {
            for (let bi = firstBold; bi <= lastBold; bi += 1) {
              outRuns.push({ ...clusterRuns[bi] });
            }
          }
          if (updatedCitations.has(cid)) {
            const newCite = updatedCitations.get(cid)!;
            let emittedNewCite = false;
            for (const suf of suffixRuns) {
              if (isSmallCiteRun(suf)) {
                if (!emittedNewCite) {
                  outRuns.push({ text: newCite, color: "0000FF", bold: false, szHalfPt: citeSz, font: defaultFont });
                  emittedNewCite = true;
                }
              } else {
                outRuns.push({ ...suf });
              }
            }
          } else {
            for (const suf of suffixRuns) {
              outRuns.push({ ...suf });
            }
          }
        } else {
          for (const cr of clusterRuns) outRuns.push({ ...cr });
        }
      } else {
        for (const cr of clusterRuns) outRuns.push({ ...cr });
      }
      narGroupIdx = cid + 1;
      continue;
    }

    // Non-scripture narration group
    const groupRuns: DocxRun[] = [];
    while (idx < origRuns.length && runClusterId[idx] < 0) {
      groupRuns.push(origRuns[idx]);
      idx += 1;
    }
    const hasScriptureAfter = idx < origRuns.length && runClusterId[idx] >= 0;
    if (updatedGroups.has(narGroupIdx)) {
      const rawReplacement = updatedGroups.get(narGroupIdx)!;
      const needLeadSp =
        isEnglishCol && outRuns.length > 0 && !/\s$/.test(outRuns[outRuns.length - 1].text) && !/^\s/.test(rawReplacement);
      const needTrailSp = isEnglishCol && hasScriptureAfter && !/\s$/.test(rawReplacement);
      outRuns.push({
        text: `${needLeadSp ? " " : ""}${rawReplacement}${needTrailSp ? " " : ""}`,
        bold: false,
        szHalfPt: bodySz,
        font: defaultFont,
      });
    } else {
      for (const gr of groupRuns) outRuns.push({ ...gr });
    }
    narGroupIdx += 1;
  }

  const joined = outRuns.map((r) => r.text).join("").trim();
  if (joined === cell.text.trim()) return undefined;
  return { text: joined, runs: outRuns };
}

function cellRunsStyleMatchesCanonical(cell: DocxCell | undefined, canonicalRuns: DocxRun[], defaultBodySz: number): boolean {
  if (!cell || canonicalRuns.length === 0) return false;
  if (cell.colors.some((c) => isRedColor(c))) return false;
  const origRuns = cloneCellRuns(cell);
  const expandChars = (runs: DocxRun[]) => {
    const out: Array<{ ch: string; blue: boolean; bold: boolean; sz: number }> = [];
    for (const r of runs) {
      const blue = isBlueColor(r.color);
      const bold = Boolean(r.bold);
      const sz = r.szHalfPt ?? defaultBodySz;
      for (const ch of r.text) {
        if (/\s/.test(ch)) continue;
        out.push({ ch, blue, bold, sz });
      }
    }
    return out;
  };
  const a = expandChars(origRuns);
  const b = expandChars(canonicalRuns);
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (a[i].ch !== b[i].ch || a[i].blue !== b[i].blue || a[i].bold !== b[i].bold || a[i].sz !== b[i].sz) {
      return false;
    }
  }
  return true;
}

function applySubjectModificationFromOld(
  updatedBody: string,
  oldBody: string | undefined,
  baseEditorialHint: string,
  segZh: string,
  segEn: string,
): { body: string; appliedComment?: string } {
  if (!updatedBody || !oldBody || !/人称已修改|改主语|人称修改/.test(baseEditorialHint)) {
    return { body: updatedBody };
  }

  // If comment specifies `改后：...`, verify this specific quote matches `改后` so other quotes in a multi-quote row aren't touched!
  const afterMatch = /改后\s*[:：]\s*([^\n；;]+)/u.exec(baseEditorialHint);
  if (afterMatch) {
    const afterProbe = normMatchKey(afterMatch[1]).slice(0, 16);
    const quoteKey = `${normMatchKey(segEn)} ${normMatchKey(segZh)}`;
    if (afterProbe.length >= 6 && !quoteKey.includes(afterProbe)) {
      return { body: updatedBody };
    }
  }

  // Restrict comparison strictly to the FIRST sentence so we never cross `.`/`?`/`!` boundaries
  const firstSentEnd = (s: string): number => {
    const m = /[.!?。！？;；](?:[”"»“'’)]|\s|$)/u.exec(s);
    return m ? m.index : s.length;
  };
  const oldSentEnd = firstSentEnd(oldBody);
  const newSentEnd = firstSentEnd(updatedBody);
  const oldSent = oldBody.slice(0, oldSentEnd);
  const newSent = updatedBody.slice(0, newSentEnd);

  // Strategy 0: Shared predicate anchor inside the opening clause (e.g. `Les gens honnêtes` vs `En outre, ils` before ` maintiennent toujours...`)
  const oldFirstCommaEnd = /[,，、]/.exec(oldSent)?.index ?? oldSent.length;
  const oldOpeningClause = oldSent.slice(0, oldFirstCommaEnd);
  if (oldOpeningClause.length >= 16) {
    const tailAnchor = oldOpeningClause.slice(-Math.min(18, Math.floor(oldOpeningClause.length * 0.55)));
    const newAnchorPos = newSent.indexOf(tailAnchor);
    if (newAnchorPos > 0 && newAnchorPos <= 110) {
      let commonBack = 0;
      const oldAnchorPos = oldOpeningClause.length - tailAnchor.length;
      while (
        commonBack < oldAnchorPos &&
        commonBack < newAnchorPos &&
        oldOpeningClause[oldAnchorPos - 1 - commonBack] === newSent[newAnchorPos - 1 - commonBack]
      ) {
        commonBack += 1;
      }
      const oldDiv = oldAnchorPos - commonBack;
      const newDiv = newAnchorPos - commonBack;
      const oldSubj0 = oldOpeningClause.slice(0, oldDiv);
      const newSubj0 = newSent.slice(0, newDiv);
      if (oldSubj0.trim() && newSubj0.trim() && normMatchKey(oldSubj0) !== normMatchKey(newSubj0)) {
        return {
          body: `${oldSubj0}${updatedBody.slice(newDiv)}`,
          appliedComment: `外文保留旧稿人称修改，附单篇原开头供核对：${newSubj0.trim()}`,
        };
      }
    }
  }

  // Strategy 1: Clause delimiter `[,，、]` inside the first sentence (relaxed lower bound >= 2 for short prefixes like `Pour eux,`)
  const findFirstClauseDelim = (s: string): number => {
    const m = /[,，、]/u.exec(s);
    return m ? m.index : -1;
  };
  const oldComma = findFirstClauseDelim(oldSent);
  const newComma = findFirstClauseDelim(newSent);
  if (oldComma >= 2 && oldComma < 160 && newComma >= 2 && newComma < 160) {
    const oldFirstClause = oldSent.slice(0, oldComma).trim();
    const newFirstClause = newSent.slice(0, newComma).trim();
    if (normMatchKey(oldFirstClause) !== normMatchKey(newFirstClause)) {
      return {
        body: `${oldFirstClause}${updatedBody.slice(newComma)}`,
        appliedComment: `外文保留旧稿人称修改，附单篇原开头供核对：${newFirstClause}${updatedBody[newComma]}`,
      };
    }
  }

  // Strategy 2: Longest common suffix within the first sentence (handles comma-less sentences & CJK/Korean/German!)
  let suf = 0;
  const maxSuf = Math.min(oldSent.length, newSent.length);
  while (suf < maxSuf && oldSent[oldSent.length - 1 - suf] === newSent[newSent.length - 1 - suf]) {
    suf += 1;
  }
  // Snap `suf` back to a clean word boundary on alphabetic scripts so we don't split mid-word
  while (
    suf > 0 &&
    suf < oldSent.length &&
    /\p{L}/u.test(oldSent[oldSent.length - suf]) &&
    /\p{L}/u.test(oldSent[oldSent.length - 1 - suf])
  ) {
    suf -= 1;
  }
  if (suf >= 12) {
    const oldSubj = oldSent.slice(0, oldSent.length - suf);
    const newSubj = newSent.slice(0, newSent.length - suf);
    if (
      oldSubj.trim().length >= 1 &&
      oldSubj.length <= 90 &&
      newSubj.trim().length >= 1 &&
      newSubj.length <= 90 &&
      normMatchKey(oldSubj) !== normMatchKey(newSubj)
    ) {
      return {
        body: `${oldSubj}${newSent.slice(newSent.length - suf)}${updatedBody.slice(newSentEnd)}`,
        appliedComment: `外文保留旧稿人称修改，附单篇原开头供核对：${newSubj.trim()}`,
      };
    }
  }

  return { body: updatedBody };
}

function buildHymnLyricsStyledRuns(text: string, bodySz: number, font: string): DocxRun[] {
  const m = /^(\d+[\s\u3000]+)([\s\S]+)$/u.exec(text);
  if (m) {
    return [
      { text: m[1], color: "0000FF", bold: false, szHalfPt: bodySz, font },
      { text: m[2], color: "0000FF", bold: true, szHalfPt: bodySz, font },
    ];
  }
  return [{ text, color: "0000FF", bold: true, szHalfPt: bodySz, font }];
}

export function runTrilingualUpdate(input: TrilingualUpdateInput): WorkflowRunResult {
  const { mode, specialProfiles = [] } = input;
  const columnScope = input.columnScope ?? "zh_en_target";
  const updateBible = Boolean(input.updateBible);
  const isZhEnScope = columnScope === "zh_en" || columnScope === "en_only";
  const allowChineseUpdate = columnScope === "zh_en_target" || columnScope === "zh_en";
  const allowEnglishCol1Update = columnScope === "zh_en_target" || columnScope === "en_target";

  const rule = isZhEnScope ? resolvePunctuationRule("英文") : input.rule;
  const langName = isZhEnScope ? "英文" : input.langName;

  // In 2-column 中英 mode (`zh_en` / `en_only`), `oldTrilingualDocx` is a 2-column (中文 + 英文) doc (only 1 file uploaded!):
  // mirror `cells[1]` (English) into a virtual `cells[2]` so the full rich-run engine updates English as `targetAfter` / `targetRuns`.
  const oldTrilingualDocx: RichDocxDocument = isZhEnScope
    ? {
        ...input.oldTrilingualDocx,
        rows: input.oldTrilingualDocx.rows.map((r) => ({
          ...r,
          cells: [r.cells[0], r.cells[1], r.cells[1] ?? r.cells[0]].filter(Boolean),
        })),
      }
    : input.oldTrilingualDocx;
  const zhEnBaseDocx: RichDocxDocument = isZhEnScope
    ? oldTrilingualDocx
    : (input.zhEnBaseDocx ?? input.oldTrilingualDocx);

  const newScriptDoc =
    isZhEnScope && input.newScriptDoc
      ? {
          ...input.newScriptDoc,
          rows: input.newScriptDoc.rows.map((r) => {
            const cat = `${r.filterCategory || ""} ${r.needExtract || ""}`;
            const isScriptureCat = /神的话|神话|经文|诗歌|摘自|卷[一二三四五六七八九十\d]|Vol\.\s*\d|《话/i.test(cat);
            if (isScriptureCat || isScriptureBarrierRow(r)) {
              return { ...r, targetLanguage: "" };
            }
            const rawTgt = (r.targetLanguage || "").trim();
            const rawEn = (r.english || "").trim();
            const tgtLooksPureEnglish =
              Boolean(rawTgt) &&
              !/[^\u0000-\u007F\u2010-\u2027\u00A0]/.test(rawTgt) &&
              !rawEn;
            return {
              ...r,
              targetLanguage: tgtLooksPureEnglish ? rawTgt : rawEn || rawTgt,
            };
          }),
        }
      : input.newScriptDoc;
  const catalog = input.catalog;

  if (mode === "dialogue_and_scripture" && !newScriptDoc) {
    throw new Error("「完整更新台词和神话和摘自」模式必须上传/提供新版剧本表格");
  }

  const activeScriptRows = newScriptDoc
    ? newScriptDoc.rows.filter((r) => isScriptureBarrierRow(r) || !isIgnorableScriptRow(r))
    : [];
  const typo = getLanguageTypographySpec(langName || rule.langCode);
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);
  const noSpaceLang = /^(?:zh|ja|km|lo|my)/i.test(rule.langCode);

  const previewRows: WorkflowRowPreview[] = [];
  let scriptCursor = 0;
  let baseCursor = 0;

  for (let i = 0; i < oldTrilingualDocx.rows.length; i += 1) {
    const row = oldTrilingualDocx.rows[i];
    const oldZh = row.cells[0]?.text ?? "";
    const oldEn = row.cells[1]?.text ?? "";
    const oldTarget = row.cells[2]?.text ?? "";
    const semantic = classifyDocxRow(row);
    const isBlue = cellHasBlueStyle(oldTrilingualDocx, i, 0) || semantic !== "dialogue";
    const hasGreenMarker = hasIgnoredGreenStyle(oldTrilingualDocx, i);

    if (!oldZh.trim() && !oldEn.trim() && !oldTarget.trim()) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: oldTarget,
        note: "空行保留",
      });
      continue;
    }

    // Cross-reference zhEnBaseDocx to detect truncation or subject modification (and editorial Word comments)
    const baseMatch = findMatchingBaseRow(oldZh, oldEn, zhEnBaseDocx.rows, baseCursor);
    if (baseMatch.rowIdx >= 0 && baseMatch.score >= 0.45) {
      baseCursor = baseMatch.rowIdx + 1;
    }
    const baseRow = baseMatch.rowIdx >= 0 ? zhEnBaseDocx.rows[baseMatch.rowIdx] : undefined;
    const baseZh = baseRow?.cells[0]?.text ?? "";
    const baseEn = baseRow?.cells[1]?.text ?? "";
    const baseRowComments =
      baseMatch.rowIdx >= 0 ? getRowCommentTexts(zhEnBaseDocx, baseMatch.rowIdx) : [];

    const effectiveZh = baseZh || oldZh;
    const effectiveEn = baseEn || oldEn;
    const zhDiffFromBase = Boolean(baseZh) && normMatchKey(baseZh) !== normMatchKey(oldZh);
    const enDiffFromBase = Boolean(baseEn) && normMatchKey(baseEn) !== normMatchKey(oldEn);

    const baseHasTruncation = /(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)/.test(`${effectiveZh} ${effectiveEn}`);
    const baseDiffersFromOld =
      Boolean(baseRow) &&
      baseMatch.score >= 0.5 &&
      (zhDiffFromBase || enDiffFromBase);
    const baseEditorialHint =
      baseRowComments.length > 0
        ? `中英底稿批注：${baseRowComments.join("；")}`
        : baseDiffersFromOld
          ? "中英底稿与旧稿存在截取或人称微调差异，请结合中英底稿复核"
          : "";

    const isScriptureLike =
      semantic === "god_words" ||
      semantic === "mixed_god_words" ||
      semantic === "citation" ||
      semantic === "bible" ||
      semantic === "hymn_title" ||
      semantic === "hymn_lyrics" ||
      isBlue;

    // Step 1: Dialogue / Title / Author rows
    if (!isScriptureLike || semantic === "dialogue" || semantic === "title" || semantic === "author") {
      if (semantic === "title" || semantic === "author") {
        const isT = semantic === "title";
        const targetShouldBeBlue = Boolean(baseRow?.cells[0]?.hasBlue || row.cells[0]?.hasBlue || row.cells[2]?.hasBlue);
        const expectedSz = isT ? typo.titleHalfPt : typo.authorHalfPt;
        const canonicalTitleRuns: DocxRun[] = oldTarget.trim()
          ? [
              {
                text: oldTarget,
                ...(targetShouldBeBlue ? { color: "0000FF" } : {}),
                bold: isT,
                szHalfPt: expectedSz,
                font: typo.fontFamily,
              },
            ]
          : [];
        const styleNeedsSync =
          Boolean(oldTarget.trim()) &&
          !cellRunsStyleMatchesCanonical(row.cells[2], canonicalTitleRuns, typo.bodyHalfPt);

        if (mode === "scripture_only") {
          if (styleNeedsSync) {
            previewRows.push({
              rowIndex: i,
              semantic,
              status: "matched",
              chinese: oldZh,
              english: oldEn,
              targetBefore: oldTarget,
              targetAfter: oldTarget,
              targetRuns: canonicalTitleRuns,
              note: isT ? "已同步标题蓝色加粗样式" : "已规范作者行字号与蓝色样式",
            });
            continue;
          }
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "skipped",
            chinese: oldZh,
            english: oldEn,
            targetBefore: oldTarget,
            targetAfter: oldTarget,
            note: "只更新神话模式：保持不变",
          });
          continue;
        }

        // Mode B title/author: advance scriptCursor past matching script title/author row if present, and NEVER fall through to alignBoundedDialogueSpan!
        let scriptMatchedTitleOrAuthor = "";
        if (activeScriptRows.length > 0) {
          const cleanT = (oldZh || baseZh).replace(/^\d{1,4}[\s　.]+/, "").trim();
          const cleanE = (oldEn || baseEn).replace(/^\d{1,4}[.\s]+/, "").trim();
          const { span, nextCursor } = alignParagraphToScriptRows(
            cleanT,
            cleanE,
            activeScriptRows,
            scriptCursor,
            { minStartScore: isT ? 0.45 : 0.65 },
          );
          if (span.rows.length > 0 && nextCursor <= scriptCursor + 3) {
            scriptCursor = nextCursor;
            scriptMatchedTitleOrAuthor = applyLanguageSpecialCleanup(
              joinTargetParts(
                span.rows
                  .map((r) => r.targetLanguage)
                  .filter((t) => !/^no need to translate/i.test(t)),
                rule,
              ),
              rule.langCode,
              { isTitle: isT, isAuthor: !isT },
            );
            if (isT && scriptMatchedTitleOrAuthor) {
              const epM = /^(\d{1,4})[.\s]+/.exec((baseEn || oldEn).trim());
              if (epM && !/^\d/.test(scriptMatchedTitleOrAuthor)) {
                scriptMatchedTitleOrAuthor = `${epM[1]}. ${scriptMatchedTitleOrAuthor}`;
              }
            }
          }
        }

        const finalHeaderTarget = scriptMatchedTitleOrAuthor || oldTarget;
        const headerChanged = Boolean(scriptMatchedTitleOrAuthor && !sameTextModuloWhitespace(scriptMatchedTitleOrAuthor, oldTarget));
        const outRuns: DocxRun[] = finalHeaderTarget.trim()
          ? [
              {
                text: finalHeaderTarget,
                ...(targetShouldBeBlue ? { color: "0000FF" } : {}),
                bold: isT,
                szHalfPt: expectedSz,
                font: typo.fontFamily,
              },
            ]
          : [];
        previewRows.push({
          rowIndex: i,
          semantic,
          status: finalHeaderTarget.trim() ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: finalHeaderTarget,
          ...(zhDiffFromBase && allowChineseUpdate ? { chineseAfter: baseZh } : {}),
          ...(enDiffFromBase && allowEnglishCol1Update ? { englishAfter: baseEn } : {}),
          ...(headerChanged || styleNeedsSync ? { targetRuns: outRuns } : {}),
          note: finalHeaderTarget.trim()
            ? headerChanged
              ? isT
                ? "标题已按新剧本更新"
                : "作者行已按新剧本更新"
              : isT
                ? "保留三语定稿标题"
                : "保留三语定稿作者行"
            : "旧稿与剧本均无作者行外文译文，请人工补充",
          ...(finalHeaderTarget.trim() ? {} : { comment: "此处缺少作者行外文译文，请按本语种惯例补充" }),
        });
        continue;
      }

      if (mode === "scripture_only") {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "skipped",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: oldTarget,
          note: hasGreenMarker ? "纯台词/非神话行（已忽略旧稿绿字标记）" : "只更新神话模式：台词保持不变",
        });
        continue;
      }

      // Mode B pure dialogue row: barrier-bounded alignment against newScriptDoc
      const nextAnchorInfo = findNextRowAnchor(oldTrilingualDocx.rows, i + 1);
      const aligned = alignBoundedDialogueSpan(oldZh, oldEn, activeScriptRows, scriptCursor, {
        hasScriptureImmediatelyAfter: nextAnchorInfo.hasScriptureBeforeAnchor,
        nextAnchor: nextAnchorInfo.anchor,
      });
      if (aligned.rows.length > 0) scriptCursor = aligned.nextCursor;

      if (aligned.rows.length === 0) {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: oldTarget,
          note: "完整更新模式：未在新剧本中对齐到此台词段，暂保留旧稿",
          comment: "新剧本未匹配到此台词段，请人工核对是否删改",
        });
        continue;
      }

      const newZh = aligned.rows.map((r) => r.chinese).join("").trim();
      const newEn = normalizeEnglishProseQuotes(
        aligned.rows.map((r) => r.english).join(" ").replace(/\s{2,}/g, " ").trim(),
      );
      const rawNewTarget = joinTargetParts(
        aligned.rows.map((r) => r.targetLanguage),
        rule,
        aligned.rows.map((r) => r.english),
      );
      const newTarget = applyLanguageSpecialCleanup(rawNewTarget, rule.langCode);

      const zhChanged = Boolean(newZh) && !sameTextModuloWhitespace(newZh, oldZh);
      const tgtChanged = Boolean(newTarget) && !sameTextModuloWhitespace(newTarget, oldTarget);
      const enChanged =
        Boolean(newEn) && !sameTextModuloWhitespace(newEn, oldEn) && (zhChanged || tgtChanged || enDiffFromBase);

      const diffParts: string[] = [];
      if (zhChanged) diffParts.push("中文");
      if (enChanged) diffParts.push("英文");
      if (tgtChanged) diffParts.push("外文");

      previewRows.push({
        rowIndex: i,
        semantic,
        status: "matched",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: tgtChanged ? newTarget : oldTarget,
        ...(zhChanged ? { chineseAfter: newZh } : {}),
        ...(enChanged ? { englishAfter: newEn } : {}),
        matchedScriptLines: aligned.rows.map((r) => r.line || String(r.rowIndex)),
        note:
          diffParts.length > 0
            ? `台词有改动并已更新（${diffParts.join("/")}）`
            : "台词与新剧本一致，无需改动",
      });
      continue;
    }

    // Step 2 (Both Mode A & Mode B): Update ALL blue parts (神话, 摘自, 诗歌, 经文)
    // Helper for syncing col0/col1 ONLY in scripture_only mode when baseRow has updated scripture/citation with rich runs intact
    const syncBaseColRuns =
      mode === "scripture_only" && baseRow
        ? {
            ...(zhDiffFromBase
              ? { chineseAfter: baseZh, chineseRuns: cloneCellRuns(baseRow.cells[0]) }
              : {}),
            ...(enDiffFromBase
              ? { englishAfter: baseEn, englishRuns: cloneCellRuns(baseRow.cells[1]) }
              : {}),
          }
        : {};

    if (semantic === "citation") {
      if (mode === "dialogue_and_scripture" && activeScriptRows.length > 0) {
        scriptCursor = advanceScriptCursorPastScripture(activeScriptRows, scriptCursor, effectiveZh, effectiveEn);
      }
      const prevSem = i > 0 ? classifyDocxRow(oldTrilingualDocx.rows[i - 1]) : "dialogue";
      const isDash =
        prevSem === "god_words" ||
        prevSem === "hymn_lyrics" ||
        prevSem === "ellipsis" ||
        /^(?:——|—|–|-)/.test(effectiveZh.trim());
      const rawUpdatedCite = formatArticleCitation(effectiveZh, semantic, catalog, rule, isDash);
      const isValidCite = Boolean(
        rawUpdatedCite &&
          !rawUpdatedCite.includes("[待") &&
          (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(rawUpdatedCite)),
      );
      const finalCite = catalog && isValidCite ? rawUpdatedCite : oldTarget;
      const citeRuns: DocxRun[] = finalCite
        ? [{ text: finalCite, color: "0000FF", bold: false, szHalfPt: typo.citationHalfPt, font: typo.fontFamily }]
        : [];
      const styleOk = cellRunsStyleMatchesCanonical(row.cells[2], citeRuns, typo.bodyHalfPt);
      const changed = finalCite !== oldTarget;
      previewRows.push({
        rowIndex: i,
        semantic,
        status: catalog && isValidCite ? "matched" : "warning",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: finalCite,
        ...(changed || !styleOk ? { targetRuns: citeRuns } : {}),
        ...syncBaseColRuns,
        note: catalog
          ? changed
            ? "已按最新摘自表更新"
            : "摘自已是最新版本"
          : "离线模式：待加载摘自汇总表核对更新",
      });
      continue;
    }

    // Unified mixed_god_words handler (handles BOTH online catalog updates AND offline Mode B dialogue updates!)
    if (semantic === "mixed_god_words") {
      const nextAnchorInfo = findNextRowAnchor(oldTrilingualDocx.rows, i + 1);
      const mixedUpdated = updateMixedGodWordsRow({
        oldRow: row,
        baseRow,
        mode,
        updateBible,
        activeScriptRows,
        scriptCursor,
        nextRowAnchor: nextAnchorInfo.anchor,
        nextRowHasScriptureBeforeAnchor: nextAnchorInfo.hasScriptureBeforeAnchor,
        catalog,
        enHtmlCatalog: input.enHtmlCatalog,
        rule,
        bodySz: typo.bodyHalfPt,
        citeSz: typo.citationHalfPt,
        font: typo.fontFamily,
        specialProfiles,
        baseEditorialHint,
        baseHasTruncation,
      });
      scriptCursor = mixedUpdated.nextScriptCursor;
      previewRows.push({
        rowIndex: i,
        semantic,
        status: !catalog || mixedUpdated.comment ? "warning" : "matched",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: mixedUpdated.targetAfter,
        ...(mixedUpdated.targetRuns ? { targetRuns: mixedUpdated.targetRuns } : {}),
        ...(mixedUpdated.chineseAfter
          ? {
              chineseAfter: mixedUpdated.chineseAfter,
              ...(mixedUpdated.chineseRuns ? { chineseRuns: mixedUpdated.chineseRuns } : {}),
            }
          : syncBaseColRuns.chineseAfter
            ? { chineseAfter: syncBaseColRuns.chineseAfter, chineseRuns: syncBaseColRuns.chineseRuns }
            : {}),
        ...(mixedUpdated.englishAfter
          ? {
              englishAfter: mixedUpdated.englishAfter,
              ...(mixedUpdated.englishRuns ? { englishRuns: mixedUpdated.englishRuns } : {}),
            }
          : syncBaseColRuns.englishAfter
            ? { englishAfter: syncBaseColRuns.englishAfter, englishRuns: syncBaseColRuns.englishRuns }
            : {}),
        note: mixedUpdated.note,
        ...(mixedUpdated.comment ? { comment: mixedUpdated.comment } : {}),
      });
      continue;
    }

    if (semantic === "bible" && !updateBible) {
      if (mode === "dialogue_and_scripture" && activeScriptRows.length > 0) {
        scriptCursor = advanceScriptCursorPastScripture(activeScriptRows, scriptCursor, effectiveZh, effectiveEn);
      }
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: oldTarget,
        note: "未勾选同时更新圣经章节：保留旧稿经文不变",
      });
      continue;
    }

    if (catalog) {
      if (mode === "dialogue_and_scripture" && activeScriptRows.length > 0) {
        scriptCursor = advanceScriptCursorPastScripture(activeScriptRows, scriptCursor, effectiveZh, effectiveEn);
      }
      if (semantic === "hymn_title") {
        const ht = lookupHymnTitleInCatalog(effectiveZh, effectiveEn, catalog, rule);
        const finalTitle = ht.found ? ht.targetText : oldTarget;
        const htRuns: DocxRun[] = finalTitle
          ? [{ text: finalTitle, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily }]
          : [];
        previewRows.push({
          rowIndex: i,
          semantic,
          status: ht.found ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: finalTitle,
          ...(ht.found || !cellRunsStyleMatchesCanonical(row.cells[2], htRuns, typo.bodyHalfPt)
            ? { targetRuns: htRuns }
            : {}),
          ...syncBaseColRuns,
          note: ht.found ? ht.note : "诗歌表未命中该歌名，暂保留旧稿",
        });
        continue;
      }

      if (semantic === "hymn_lyrics") {
        const h = lookupHymnLineInCatalog(effectiveZh, effectiveEn, catalog, rule);
        const finalLyrics = h.found ? h.targetText : oldTarget;
        const hlRuns = finalLyrics ? buildHymnLyricsStyledRuns(finalLyrics, typo.bodyHalfPt, typo.fontFamily) : [];
        previewRows.push({
          rowIndex: i,
          semantic,
          status: h.found ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: finalLyrics,
          ...(h.found || !cellRunsStyleMatchesCanonical(row.cells[2], hlRuns, typo.bodyHalfPt)
            ? { targetRuns: hlRuns }
            : {}),
          ...syncBaseColRuns,
          note: h.found ? h.note : "诗歌库未命中，暂保留旧稿",
        });
        continue;
      }

      if (semantic === "bible") {
        const b = lookupBibleInCatalog(effectiveZh, effectiveEn, catalog, specialProfiles);
        const parsedOldBible = parseOldTargetCellIntoSlots(row.cells[2]);
        const oldBibleCite = parsedOldBible.scriptureSlots[0]?.oldCitation || "";
        const validBibleCite =
          b.targetCitationRef && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(b.targetCitationRef))
            ? b.targetCitationRef
            : oldBibleCite;
        const bodyClean = b.found && b.targetText ? stripOuterDoubleQuotes(b.targetText).trim() : "";
        let finalBibleText = oldTarget;
        let bibleRuns: DocxRun[] | undefined;

        if (bodyClean) {
          const openQ = rule.doubleOpen || "“";
          const closeQ = rule.doubleClose || "”";
          const pChar = rule.sentencePeriodChar ?? ".";
          const endsQB = /[!?！？…]$/u.test(bodyClean);
          const hasQuotesInSource = /^[“"«„「『]/.test(effectiveZh.trim()) || /^[“"«„]/.test(oldTarget.trim());
          const runsB: DocxRun[] = [];
          if (hasQuotesInSource) {
            let bFinal = bodyClean;
            let trailP = "";
            if (validBibleCite) {
              if (!endsQB && !rule.periodInsideQuoteNotAfterCitation) {
                bFinal = bFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
              }
              if (!rule.periodInsideQuoteNotAfterCitation && pChar) trailP = pChar;
            }
            runsB.push({ text: openQ, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
            runsB.push({ text: bFinal, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
            runsB.push({
              text: validBibleCite && !noSpaceLang ? `${closeQ} ` : closeQ,
              color: "0000FF",
              bold: false,
              szHalfPt: typo.bodyHalfPt,
              font: typo.fontFamily,
            });
            if (validBibleCite) {
              runsB.push({
                text: validBibleCite,
                color: "0000FF",
                bold: false,
                szHalfPt: typo.citationHalfPt,
                font: typo.fontFamily,
              });
              if (trailP) {
                runsB.push({
                  text: trailP,
                  color: "0000FF",
                  bold: false,
                  szHalfPt: typo.bodyHalfPt,
                  font: typo.fontFamily,
                });
              }
            }
          } else {
            runsB.push({
              text: validBibleCite && !noSpaceLang ? `${bodyClean} ` : bodyClean,
              color: "0000FF",
              bold: true,
              szHalfPt: typo.bodyHalfPt,
              font: typo.fontFamily,
            });
            if (validBibleCite) {
              runsB.push({
                text: validBibleCite,
                color: "0000FF",
                bold: false,
                szHalfPt: typo.citationHalfPt,
                font: typo.fontFamily,
              });
            }
          }
          bibleRuns = runsB;
          finalBibleText = applyLanguageSpecialCleanup(runsB.map((r) => r.text).join("").trim(), rule.langCode, {
            isBible: true,
          });
        }

        const comments = [b.comment, baseEditorialHint].filter(Boolean).join("；");
        previewRows.push({
          rowIndex: i,
          semantic,
          status: b.found && !b.fromOnlineBible && !comments ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: finalBibleText,
          ...(bibleRuns ? { targetRuns: bibleRuns } : {}),
          ...syncBaseColRuns,
          note: b.found ? b.note : "圣经库未命中，暂保留旧稿经文",
          ...(comments ? { comment: comments } : {}),
        });
        continue;
      }

      // Standalone god_words: extract from latest 单篇 cropped by 中英底稿, preserving speaker prefix + quotes + runs + 人称已修改
      let hasFollowingStandaloneCite = false;
      let standaloneCiteHint: string | undefined;
      for (let k = i + 1; k < oldTrilingualDocx.rows.length; k += 1) {
        const kSem = classifyDocxRow(oldTrilingualDocx.rows[k]);
        if (kSem === "god_words" || kSem === "ellipsis") continue;
        if (kSem === "citation") {
          hasFollowingStandaloneCite = true;
          standaloneCiteHint = `${oldTrilingualDocx.rows[k]?.cells[0]?.text ?? ""} ${oldTrilingualDocx.rows[k]?.cells[1]?.text ?? ""}`.trim();
        }
        break;
      }
      const zhNoSpk = effectiveZh.trim().replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, "");
      const enNoSpk = effectiveEn.trim().replace(/^(?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*/i, "");
      const sourceHasOuterQuotes = /^[“"«„「『]/.test(zhNoSpk) || /^[“"«„"']/.test(enNoSpk);
      const omitStandaloneOuterQuotes =
        !sourceHasOuterQuotes || (rule.langCode === "ko" && hasFollowingStandaloneCite);

      const g = lookupGodWordsInCatalog(effectiveZh, effectiveEn, catalog, rule, specialProfiles, standaloneCiteHint);
      const parsedOldGod = parseOldTargetCellIntoSlots(row.cells[2]);
      const oldGodSlot = parsedOldGod.scriptureSlots[0];

      let finalGodText = oldTarget;
      let godRuns: DocxRun[] | undefined;
      let canonZhUpdate: { chineseAfter: string; chineseRuns: DocxRun[] } | undefined;
      let canonEnUpdate: { englishAfter: string; englishRuns: DocxRun[] } | undefined;
      const extraGodComments: string[] = [g.comment, baseEditorialHint].filter(Boolean) as string[];

      if (g.found && g.targetText) {
        let spkPrefix = oldGodSlot?.speakerPrefix || "";
        if (!spkPrefix) {
          if (/^全能神说[：:]/.test(effectiveZh.trim()) || /^Almighty God says:/i.test(effectiveEn.trim())) {
            spkPrefix = `${(catalog.godSaysText || "Almighty God says:").trim()} `;
          } else if (/^神说[：:]/.test(effectiveZh.trim()) || /^God says:/i.test(effectiveEn.trim())) {
            spkPrefix = `${(catalog.commonFixedTerms.get("神说：") || catalog.godSaysText || "God says:").trim()} `;
          }
        }
        if (rule.langCode === "ko" && spkPrefix) {
          spkPrefix = spkPrefix
            .replace(/전능하신\s*하나님이\s*말씀하셨다\.?(\s*)$/, "전능하신 하나님께서 말씀하셨습니다.$1")
            .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\.?(\s*)$/, "하나님께서 말씀하셨습니다.$1");
        }
        // Strip duplicate speaker prefix if `g.targetText` already included it
        let cleanBody = g.targetText.trim();
        if (spkPrefix && cleanBody.startsWith(spkPrefix.trim())) {
          cleanBody = cleanBody.slice(spkPrefix.trim().length).trim();
        }
        cleanBody = stripOuterDoubleQuotes(cleanBody).trim();

        const subjRes = applySubjectModificationFromOld(
          cleanBody,
          oldGodSlot?.body,
          baseEditorialHint,
          effectiveZh,
          effectiveEn,
        );
        cleanBody = subjRes.body;
        if (subjRes.appliedComment) extraGodComments.push(subjRes.appliedComment);

        cleanBody = normalizeBlockInnerQuotes([cleanBody], rule)[0] ?? cleanBody;
        cleanBody = applyLanguageSpecialCleanup(cleanBody, rule.langCode, { isGodWords: true }).trim();

        const pChar = rule.sentencePeriodChar ?? ".";
        const endsQB = /[!?！？…]$/u.test(cleanBody);
        const runsG: DocxRun[] = [];
        if (spkPrefix) {
          runsG.push({
            text: noSpaceLang ? spkPrefix.trim() : spkPrefix,
            color: "0000FF",
            bold: false,
            szHalfPt: typo.bodyHalfPt,
            font: typo.fontFamily,
          });
        }

        if (omitStandaloneOuterQuotes) {
          if (!endsQB && pChar && !cleanBody.endsWith(pChar)) {
            cleanBody = `${cleanBody}${pChar}`;
          }
          pushStyledScriptureBodyRuns(runsG, cleanBody, typo.bodyHalfPt, typo.citationHalfPt, typo.fontFamily, noSpaceLang);
        } else {
          const openQ = rule.doubleOpen || "“";
          const closeQ = rule.doubleClose || "”";
          let closingRun = closeQ;
          if (!endsQB) {
            if (rule.periodMode === "outside") {
              cleanBody = cleanBody.replace(new RegExp(`\\${pChar}\\s*$`), "");
              closingRun = `${closeQ}${pChar}`;
            } else if (!cleanBody.endsWith(pChar) && pChar) {
              cleanBody = `${cleanBody}${pChar}`;
            }
          }
          runsG.push({ text: openQ, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
          pushStyledScriptureBodyRuns(runsG, cleanBody, typo.bodyHalfPt, typo.citationHalfPt, typo.fontFamily, noSpaceLang);
          runsG.push({ text: closingRun, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
        }

        godRuns = runsG;
        finalGodText = applyLanguageSpecialCleanup(runsG.map((r) => r.text).join("").trim(), rule.langCode, {
          isGodWords: true,
        });

        // Synchronize Chinese (Col 1) and English (Col 2) standalone God's words with canonical single-article
        const hasExplicitPronounComment = /^中英底稿批注：[\s\S]*(?:人称|改主语|主语|pronoun)/i.test(baseEditorialHint);
        if (g.chineseText && !hasExplicitPronounComment) {
          const zhSpkM = /^((?:全能神说|神说|主耶稣说)[：:]\s*)/.exec(effectiveZh.trim());
          let cZh = stripOuterDoubleQuotes(g.chineseText).trim();
          if (sourceHasOuterQuotes) {
            cZh = normalizeBlockInnerQuotes([cZh], ZH_INNER_QUOTE_RULE)[0] ?? cZh;
          }
          const zhRunsOut: DocxRun[] = [];
          const zhSz = (baseRow || row).cells[0]?.maxSzHalfPt || 24;
          if (zhSpkM) zhRunsOut.push({ text: zhSpkM[1], color: "0000FF", bold: false, szHalfPt: zhSz, font: "宋体" });
          if (sourceHasOuterQuotes) zhRunsOut.push({ text: "“", color: "0000FF", bold: false, szHalfPt: zhSz, font: "宋体" });
          pushStyledScriptureBodyRuns(zhRunsOut, cZh, zhSz, 21, "宋体", true);
          if (sourceHasOuterQuotes) zhRunsOut.push({ text: "”", color: "0000FF", bold: false, szHalfPt: zhSz, font: "宋体" });
          const fullZhStr = zhRunsOut.map((r) => r.text).join("").trim();
          if (fullZhStr && fullZhStr !== oldZh.trim()) {
            canonZhUpdate = { chineseAfter: fullZhStr, chineseRuns: zhRunsOut };
          }
        }
        if (g.englishText && !hasExplicitPronounComment) {
          const enSpkM = /^((?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*)/i.exec(effectiveEn.trim());
          let cEn = normalizeEnglishProseQuotes(stripOuterDoubleQuotes(g.englishText).trim());
          if (sourceHasOuterQuotes) {
            cEn = normalizeBlockInnerQuotes([cEn], EN_CURLY_QUOTE_RULE)[0] ?? cEn;
          }
          const enRunsOut: DocxRun[] = [];
          const enSz = (baseRow || row).cells[1]?.maxSzHalfPt || 24;
          if (enSpkM) enRunsOut.push({ text: enSpkM[1], color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
          if (sourceHasOuterQuotes) enRunsOut.push({ text: "“", color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
          pushStyledScriptureBodyRuns(enRunsOut, cEn, enSz, 21, "Times New Roman", false);
          if (sourceHasOuterQuotes) enRunsOut.push({ text: "”", color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
          const fullEnStr = enRunsOut.map((r) => r.text).join("").trim();
          if (fullEnStr && fullEnStr !== oldEn.trim()) {
            canonEnUpdate = { englishAfter: fullEnStr, englishRuns: enRunsOut };
          }
        }
      }

      const needsReview = !g.found || g.isTruncatedOrModified || baseHasTruncation || extraGodComments.length > 0;
      if (!g.found) {
        extraGodComments.push("单篇库未精准匹配此段神话首尾，已保留旧稿原文，请人工核对摘取");
      }
      // Supplement canonical ZH/EN from local English HTML library when foreign single-article lacked English column
      if (g.found && input.enHtmlCatalog && (!canonZhUpdate || !canonEnUpdate)) {
        const hasExplicitPronounComment = /^中英底稿批注：[\s\S]*(?:人称|改主语|主语|pronoun)/i.test(baseEditorialHint);
        if (!hasExplicitPronounComment) {
          const enHtmlRes = lookupGodWordsInCatalog(
            effectiveZh,
            effectiveEn,
            input.enHtmlCatalog,
            resolvePunctuationRule("英文"),
            specialProfiles,
            standaloneCiteHint,
          );
          if (enHtmlRes.found && enHtmlRes.targetText && !canonEnUpdate) {
            const enSpkM = /^((?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*)/i.exec(effectiveEn.trim());
            let cEn = normalizeEnglishProseQuotes(stripOuterDoubleQuotes(enHtmlRes.targetText).trim());
            if (sourceHasOuterQuotes) {
              cEn = normalizeBlockInnerQuotes([cEn], EN_CURLY_QUOTE_RULE)[0] ?? cEn;
            }
            const enRunsOut: DocxRun[] = [];
            const enSz = (baseRow || row).cells[1]?.maxSzHalfPt || 24;
            if (enSpkM) enRunsOut.push({ text: enSpkM[1], color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
            if (sourceHasOuterQuotes) enRunsOut.push({ text: "“", color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
            pushStyledScriptureBodyRuns(enRunsOut, cEn, enSz, 21, "Times New Roman", false);
            if (sourceHasOuterQuotes) enRunsOut.push({ text: "”", color: "0000FF", bold: false, szHalfPt: enSz, font: "Times New Roman" });
            const fullEnStr = enRunsOut.map((r) => r.text).join("").trim();
            if (fullEnStr && fullEnStr !== oldEn.trim()) {
              canonEnUpdate = { englishAfter: fullEnStr, englishRuns: enRunsOut };
            }
          }
        }
      }
      const mergedComment = [...new Set(extraGodComments)].join("；");
      previewRows.push({
        rowIndex: i,
        semantic,
        status: g.found && !needsReview ? "matched" : "warning",
        chinese: oldZh,
        english: enForDisplay(oldEn, baseEn),
        targetBefore: oldTarget,
        targetAfter: finalGodText,
        ...(godRuns ? { targetRuns: godRuns } : {}),
        ...syncBaseColRuns,
        ...(canonZhUpdate ?? {}),
        ...(canonEnUpdate ?? {}),
        note: g.found ? g.note : "单篇库未命中，暂保留旧稿",
        ...(mergedComment ? { comment: mergedComment } : {}),
      });
      continue;
    }

    // Offline fallback for standalone god_words / bible / hymn rows (mixed_god_words is already handled above!)
    const refreshed = applyArticleTypographyRules(oldTarget, rule, {
      isGodWords: semantic === "god_words",
      isHymnLine: semantic === "hymn_lyrics",
    });
    const extraComments = collectLanguageSpecialComments(`${refreshed} ${effectiveZh} ${effectiveEn}`, rule.langCode, {
      isBible: semantic === "bible",
      isGodWords: semantic === "god_words",
      isTruncated: baseHasTruncation,
      customProfiles: specialProfiles,
    });
    const offlineReasons = [
      baseHasTruncation
        ? "中英底稿含省略号截取，加载云端单篇后将按中英底稿自动截取替换"
        : "待加载云端单篇库后自动更新最新蓝色神话/摘自/诗歌/经文",
      baseEditorialHint,
      ...extraComments,
    ].filter(Boolean);

    previewRows.push({
      rowIndex: i,
      semantic,
      status: "warning",
      chinese: oldZh,
      english: enForDisplay(oldEn, baseEn),
      targetBefore: oldTarget,
      targetAfter: applyLanguageSpecialCleanup(refreshed || oldTarget, rule.langCode, {
        isBible: semantic === "bible",
        isGodWords: semantic === "god_words",
      }),
      ...syncBaseColRuns,
      note: baseEditorialHint
        ? `已识别底稿修改提示（${baseEditorialHint.slice(0, 36)}），加载云端库后自动对齐更新`
        : "已识别蓝色神话/诗歌/摘自槽位并保留排版（加载单篇库后将自动替换最新译文）",
      comment: offlineReasons.join("；"),
    });
  }

  // Enforce columnScope locks:
  // - If `!allowChineseUpdate` (`target_only`, `en_target`, `en_only`), strictly preserve original Col 0 Chinese untouched!
  // - If `!allowEnglishCol1Update` (`target_only`, or `isZhEnScope` where Col 1 comes from `targetAfter`), clear `englishAfter`/`englishRuns`!
  for (const pr of previewRows) {
    if (!allowChineseUpdate) {
      delete pr.chineseAfter;
      delete pr.chineseRuns;
    }
    if (!allowEnglishCol1Update) {
      delete pr.englishAfter;
      delete pr.englishRuns;
      if (columnScope === "target_only") {
        pr.english = input.oldTrilingualDocx.rows[pr.rowIndex]?.cells[1]?.text ?? pr.english;
      }
    }
    if (columnScope === "target_only" && pr.note.startsWith("台词有改动并已更新（")) {
      pr.note = pr.note
        .replace(/中文\/?/g, "")
        .replace(/英文\/?/g, "")
        .replace(/\/$/, "")
        .replace(/台词有改动并已更新（\s*）/, "外文台词与新剧本一致（中英列已锁定不更新）");
    } else if (!allowChineseUpdate && pr.note.startsWith("台词有改动并已更新（")) {
      pr.note = pr.note
        .replace(/中文\/?/g, "")
        .replace(/\/$/, "")
        .replace(/台词有改动并已更新（\s*）/, "仅中文有微调（当前设为不更新中文，已保持原样）");
    }
    if (isZhEnScope && pr.note.includes("外文")) {
      pr.note = pr.note.replace(/英文\/外文/g, "英文").replace(/外文/g, "英文");
    }
  }

  const scopeLabel =
    columnScope === "target_only"
      ? "只更新外文（中英不更）"
      : columnScope === "en_target"
        ? "英外更新（中文不更新）"
        : columnScope === "zh_en"
          ? "中英更新（中+英双列）"
          : columnScope === "en_only"
            ? "中英稿更新（只更新英文）"
            : "三语更新（中+英+外）";

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "trilingual-update",
      title: input.oldTrilingualDocx.topParagraphs[0] || `${scopeLabel}结果`,
      langName,
      modeLabel:
        mode === "scripture_only"
          ? `${scopeLabel} · 只更新神话和摘自`
          : `${scopeLabel} · 完整更新台词和神话和摘自`,
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: input.oldTrilingualDocx,
      sourceScript: input.newScriptDoc,
      isRtl: isRtlLanguage(rule),
      ...(isZhEnScope ? { keepTwoColumns: true } : {}),
      columnScope,
    },
    rule,
  );
}

function enForDisplay(oldEn: string, baseEn: string): string {
  return oldEn || baseEn;
}

interface OldScriptureSlot {
  speakerPrefix: string;
  openWrapper?: string;
  closeWrapper?: string;
  body: string;
  hadPeriodInsideCloseQuote: boolean;
  oldCitation: string;
  hadPeriodAfterCitationOrQuote: boolean;
  hadBlackPeriodAfterQuote: boolean;
}

interface ParsedOldTargetCell {
  narrationChunks: string[];
  scriptureSlots: OldScriptureSlot[];
}

/**
 * Robustly segments an existing target-language cell (`oldRow.cells[2]`) into alternating
 * `[narration[0], slot[0], narration[1], slot[1], ..., narration[N]]`:
 * - Handles black `«` / `»` at quote boundaries
 * - Handles mid-quote `(Oui.)` / `(Si.)` / `(Non.)` / `[…]` AND mid-quote Bible refs like `” (Matthieu 7:22-23) ` without splitting one quote into two!
 * - Handles nested parentheses in citations `(La Parole, ... (19))` and non-ASCII sentence periods (`।`/`។`/`။`/`։`/`。`)
 * - Preserves multilingual blue speaker prefixes (`isBlueNonBold` ending with `:`/`：`)
 * - Distinguishes blue vs black period after closing quote (`hadBlackPeriodAfterQuote`)
 */
function parseOldTargetCellIntoSlots(cell: DocxCell | undefined): ParsedOldTargetCell {
  if (!cell) return { narrationChunks: [""], scriptureSlots: [] };

  interface FlatPiece {
    text: string;
    isCoreBoldScripture: boolean;
    isBlueNonBold: boolean;
    isSmallCite: boolean;
  }

  const pieces: FlatPiece[] = [];
  for (let pi = 0; pi < cell.paragraphs.length; pi += 1) {
    if (pi > 0 && pieces.length > 0) {
      pieces[pieces.length - 1].text += "\n";
    }
    for (const r of cell.paragraphs[pi].runs) {
      if (!r.text) continue;
      const blue = isBlueColor(r.color);
      const red = isRedColor(r.color);
      const bold = Boolean(r.bold);
      const isCore = bold && (blue || red);
      const isBlueNb = blue && !bold;
      const isSmall = (blue || red) && !bold && r.szHalfPt !== undefined && r.szHalfPt <= 22;
      const prev = pieces[pieces.length - 1];
      if (
        prev &&
        prev.isCoreBoldScripture === isCore &&
        prev.isBlueNonBold === isBlueNb &&
        prev.isSmallCite === isSmall
      ) {
        prev.text += r.text;
      } else {
        pieces.push({ text: r.text, isCoreBoldScripture: isCore, isBlueNonBold: isBlueNb, isSmallCite: isSmall });
      }
    }
  }

  // Merge core bold scripture pieces across mid-quote short parentheticals `(Oui.)`, `[…]`, AND mid-quote embedded Bible citations `’ (Matthieu 7:22-23) `
  const merged: Array<{ kind: "other" | "core"; text: string; pieces?: FlatPiece[] }> = [];
  let idx = 0;
  while (idx < pieces.length) {
    const cur = pieces[idx];
    if (!cur.isCoreBoldScripture) {
      const prev = merged[merged.length - 1];
      if (prev && prev.kind === "other") {
        prev.text += cur.text;
        prev.pieces!.push(cur);
      } else {
        merged.push({ kind: "other", text: cur.text, pieces: [cur] });
      }
      idx += 1;
      continue;
    }

    let body = cur.text;
    let nextIdx = idx + 1;
    while (nextIdx + 1 < pieces.length && !pieces[nextIdx].isCoreBoldScripture) {
      const mid = pieces[nextIdx];
      // Case A: 1 non-bold bridge piece followed immediately by bold scripture (e.g. `(Oui.)`, `[…]`, or ` (Matthieu 7:22-23) `)
      const isShortBridge =
        pieces[nextIdx + 1].isCoreBoldScripture &&
        ((!/[»”"❞」』≫》]/u.test(mid.text) &&
          /^[\s\u00A0]*(?:[（(][^()（）\n]{1,180}[)）]|\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|…|\.\.\.)?[\s\u00A0]*$/u.test(
            mid.text,
          )) ||
          (mid.isBlueNonBold &&
            !/»/.test(mid.text) &&
            /^[\s\u00A0’'”"]*[（(][^()（）\n]{2,40}?\d+\s*[,:：]\s*\d+[^()（）\n]*[)）][\s\u00A0.]*$/u.test(mid.text)));
      if (isShortBridge) {
        body += mid.text + pieces[nextIdx + 1].text;
        nextIdx += 2;
        continue;
      }
      // Case B: 2-3 bridge pieces for embedded Bible ref (`’ ` + `isSmallCite (Matthieu 7:22-23)` + optional `. ` + bold scripture)
      if (
        (mid.isSmallCite || /^[\s\u00A0’'”"]+$/u.test(mid.text)) &&
        nextIdx + 2 < pieces.length &&
        pieces[nextIdx + 1].isSmallCite &&
        pieces[nextIdx + 2].isCoreBoldScripture
      ) {
        body += mid.text + pieces[nextIdx + 1].text + pieces[nextIdx + 2].text;
        nextIdx += 3;
        continue;
      }
      break;
    }
    merged.push({ kind: "core", text: body });
    idx = nextIdx;
  }

  const coreIndices = merged.map((m, i) => (m.kind === "core" ? i : -1)).filter((i) => i >= 0);
  if (coreIndices.length === 0) {
    // Support 【缺翻译】 drafts containing empty quote placeholders like `Svemogući Bog kaže: „” (Riječ. Svezak 3...).`
    const emptyQuoteRe =
      /([^\n.!?;。！？；]{2,48}[:：]\s*)?([„“«『「])\s*([”"“»』」])(\s*(?:\((?:[^()\n]|\([^()\n]{1,30}\)){2,260}\)|\[(?:[^[\]\n]|\[[^[\]\n]{1,30}\]){2,260}\]))?(\s*[.。।។။։])?/gu;
    const rawTxt = cell.text || "";
    const empMatches = [...rawTxt.matchAll(emptyQuoteRe)];
    if (empMatches.length > 0) {
      const narChunks: string[] = [];
      const slots: OldScriptureSlot[] = [];
      let lastEnd = 0;
      for (const em of empMatches) {
        const mIdx = em.index ?? 0;
        narChunks.push(rawTxt.slice(lastEnd, mIdx));
        slots.push({
          speakerPrefix: em[1] ? `${em[1].trim()} ` : "",
          openWrapper: em[2],
          body: "",
          closeWrapper: em[3],
          hadPeriodInsideCloseQuote: false,
          oldCitation: (em[4] || "").trim(),
          hadPeriodAfterCitationOrQuote: Boolean(em[5]?.trim()),
          hadBlackPeriodAfterQuote: false,
        });
        lastEnd = mIdx + em[0].length;
      }
      narChunks.push(rawTxt.slice(lastEnd));
      return { narrationChunks: narChunks, scriptureSlots: slots };
    }
    return { narrationChunks: [cell.text], scriptureSlots: [] };
  }

  const narrationChunks: string[] = [];
  const scriptureSlots: OldScriptureSlot[] = [];
  const PERIOD_CHARS_CLASS = "[.。।។။։]";

  for (let ci = 0; ci <= coreIndices.length; ci += 1) {
    const startM = ci === 0 ? 0 : coreIndices[ci - 1] + 1;
    const endM = ci < coreIndices.length ? coreIndices[ci] : merged.length;
    const subPieces = merged.slice(startM, endM).flatMap((m) => m.pieces ?? []);
    let betweenText = subPieces.map((p) => p.text).join("");

    // 1. Peel closing quote + inline citation + trailing period from START of `betweenText`
    if (ci > 0) {
      const prevSlot = scriptureSlots[ci - 1];
      const closeAndCiteRe = new RegExp(
        `^(\\s*)(${PERIOD_CHARS_CLASS}?)(\\s*)(»|[”"“❞」』’'≫》])(\\s*(?:\\((?:[^()\\n]|\\([^()\\n]{1,30}\\)){2,260}\\)|\\[(?:[^[\\]\\n]|\\[[^[\\]\\n]{1,30}\\]){2,260}\\]))?(\\s*${PERIOD_CHARS_CLASS})?`,
        "u",
      );
      const mClose = closeAndCiteRe.exec(betweenText);
      if (mClose) {
        prevSlot.hadPeriodInsideCloseQuote = Boolean(mClose[2]);
        prevSlot.closeWrapper = mClose[4];
        if (mClose[5]) {
          prevSlot.oldCitation = mClose[5].trim().replace(new RegExp(`${PERIOD_CHARS_CLASS}\\s*$`, "u"), "").trim();
        }
        const hadTrailingP = Boolean(mClose[6] && new RegExp(PERIOD_CHARS_CLASS, "u").test(mClose[6]));
        prevSlot.hadPeriodAfterCitationOrQuote = hadTrailingP;
        if (hadTrailingP && !mClose[5]) {
          // Check whether the period character right after `»` came from a non-blue (black) run (e.g. Sample 67 R7 `« Title ? ».`)
          const periodOffset = mClose[0].length - 1;
          let acc = 0;
          for (const sp of subPieces) {
            if (periodOffset >= acc && periodOffset < acc + sp.text.length) {
              if (!sp.isBlueNonBold && !sp.isSmallCite) {
                prevSlot.hadBlackPeriodAfterQuote = true;
              }
              break;
            }
            acc += sp.text.length;
          }
        }
        betweenText = betweenText.slice(mClose[0].length);
      }
    }

    // 2. Peel optional blue speaker prefix + opening quote from END of `betweenText`
    let nextSpeakerPrefix = "";
    let nextOpenWrapper = "";
    if (ci < coreIndices.length) {
      const openQuoteTailRe = /([«“"„「『‘'≪《][\s\u00A0]*)$/u;
      const mOpen = openQuoteTailRe.exec(betweenText);
      if (mOpen) {
        nextOpenWrapper = mOpen[1].trim();
        betweenText = betweenText.slice(0, mOpen.index);
      }
      // Multilingual blue speaker prefix check: if the trailing blue non-bold run ends with `:` / `：` (up to 48 chars), preserve it as blue speaker prefix!
      const lastMeaningful = [...subPieces]
        .reverse()
        .find((p) => p.text.trim().length > 0 && !/^[«“"„「『‘'≪《\s\u00A0]+$/u.test(p.text));
      if (lastMeaningful?.isBlueNonBold) {
        const spkTailMultilangRe = /([^\n.!?;。！？；]{2,48}[:：]\s*)$/u;
        const mSpk = spkTailMultilangRe.exec(betweenText);
        if (mSpk && lastMeaningful.text.includes(mSpk[1].trim().slice(-4))) {
          nextSpeakerPrefix = `${mSpk[1].trim()} `;
          betweenText = betweenText.slice(0, mSpk.index);
        }
      }

      scriptureSlots.push({
        speakerPrefix: nextSpeakerPrefix,
        openWrapper: nextOpenWrapper,
        body: merged[coreIndices[ci]].text,
        hadPeriodInsideCloseQuote: false,
        oldCitation: "",
        hadPeriodAfterCitationOrQuote: false,
        hadBlackPeriodAfterQuote: false,
      });
    }

    narrationChunks.push(betweenText);
  }

  return { narrationChunks, scriptureSlots };
}

const EMBEDDED_SCRIPTURE_NONBOLD_RE =
  /([’'‘»”"]\s*)([（(][^()（）\n]{2,40}?\d+\s*[,:：]\s*\d+[^()（）\n]*[)）])|([?？!！.。][\s\u00A0]*)([（(][^()（）\d\n]{1,180}[)）])/gu;

function pushStyledScriptureBodyRuns(
  runs: DocxRun[],
  bodyText: string,
  bodySz: number,
  citeSz: number,
  font: string,
  noSpaceLang = false,
): void {
  if (!bodyText) return;
  let pos = 0;
  for (const m of bodyText.matchAll(EMBEDDED_SCRIPTURE_NONBOLD_RE)) {
    const matchIdx = m.index ?? 0;
    if (m[2] !== undefined) {
      // Embedded mid-quote Bible citation -> 10.5pt blue non-bold
      const cStart = matchIdx + m[1].length;
      const cEnd = cStart + m[2].length;
      if (cStart > pos) {
        runs.push({ text: bodyText.slice(pos, cStart), color: "0000FF", bold: true, szHalfPt: bodySz, font });
      }
      runs.push({ text: m[2], color: "0000FF", bold: false, szHalfPt: citeSz, font });
      pos = cEnd;
    } else if (m[4] !== undefined) {
      // Congregation response `(Si.)` / `(Non.)` / `(Oui.)` -> 12pt blue non-bold
      const pStart = matchIdx + m[3].length;
      const pEnd = pStart + m[4].length;
      if (pStart > pos) {
        runs.push({ text: bodyText.slice(pos, pStart), color: "0000FF", bold: true, szHalfPt: bodySz, font });
      }
      const afterParen = !noSpaceLang && bodyText[pEnd] && !/\s/.test(bodyText[pEnd]) ? `${m[4]} ` : m[4];
      runs.push({ text: afterParen, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      pos = pEnd;
    }
  }
  if (pos < bodyText.length) {
    runs.push({ text: bodyText.slice(pos), color: "0000FF", bold: true, szHalfPt: bodySz, font });
  }
}

function pushNarrationRunsWithIdioms(
  runs: DocxRun[],
  text: string,
  blueIdiomsZh: string[],
  catalog: LanguageCatalog | undefined,
  bodySz: number,
  font: string,
): void {
  if (!text) return;
  if (!catalog || blueIdiomsZh.length === 0 || catalog.idioms.length === 0) {
    runs.push({ text, bold: false, szHalfPt: bodySz, font });
    return;
  }
  const targetIdioms: string[] = [];
  for (const zhIdiom of blueIdiomsZh) {
    const cleanI = normMatchKey(stripOuterDoubleQuotes(zhIdiom).trim());
    if (!cleanI) continue;
    const hit = catalog.idioms.find((id) => id.zhVariants.some((v) => normMatchKey(v) === cleanI));
    if (hit?.targetText) targetIdioms.push(stripOuterDoubleQuotes(hit.targetText).trim());
  }
  if (targetIdioms.length === 0) {
    runs.push({ text, bold: false, szHalfPt: bodySz, font });
    return;
  }

  let cursor = 0;
  while (cursor < text.length) {
    let bestPos = -1;
    let bestLen = 0;
    for (const ti of targetIdioms) {
      if (!ti) continue;
      const p = text.indexOf(ti, cursor);
      if (p >= 0 && (bestPos < 0 || p < bestPos || (p === bestPos && ti.length > bestLen))) {
        bestPos = p;
        bestLen = ti.length;
      }
    }
    if (bestPos < 0) {
      runs.push({ text: text.slice(cursor), bold: false, szHalfPt: bodySz, font });
      break;
    }
    if (bestPos > cursor) {
      runs.push({ text: text.slice(cursor, bestPos), bold: false, szHalfPt: bodySz, font });
    }
    runs.push({ text: text.slice(bestPos, bestPos + bestLen), color: "0000FF", bold: false, szHalfPt: bodySz, font });
    cursor = bestPos + bestLen;
  }
}

interface UpdateMixedGodWordsOpts {
  oldRow: DocxTableRow;
  baseRow?: DocxTableRow;
  mode: TrilingualUpdateInput["mode"];
  updateBible: boolean;
  activeScriptRows: ExtendedScriptRow[];
  scriptCursor: number;
  nextRowAnchor?: DialogueAnchor;
  nextRowHasScriptureBeforeAnchor: boolean;
  catalog?: LanguageCatalog;
  enHtmlCatalog?: LanguageCatalog;
  rule: TrilingualUpdateInput["rule"];
  bodySz: number;
  citeSz: number;
  font: string;
  specialProfiles: LanguageSpecialRuleProfile[];
  baseEditorialHint: string;
  baseHasTruncation: boolean;
}

type MixedWorkUnit =
  | {
      kind: "narration_group";
      narIdx: number;
      zhText: string;
      enText: string;
      oldZhText: string;
      oldEnText: string;
      blueIdiomsZh: string[];
    }
  | {
      kind: "god_words_block";
      godIdx: number;
      seg: DocxStyledSegment;
    }
  | {
      kind: "citation";
      seg: DocxStyledSegment;
    };

function buildMixedWorkUnits(oldRow: DocxTableRow, baseRow?: DocxTableRow): MixedWorkUnit[] {
  const srcSegs = extractStyledSegmentsFromRow(baseRow || oldRow);
  const oldSegs = extractStyledSegmentsFromRow(oldRow);

  // Extract old narration groups from `oldRow` so Mode B compares new script against `oldRow` (never reverting newer `oldRow` text to older `baseRow`!)
  const oldNarZhGroups: string[] = [];
  const oldNarEnGroups: string[] = [];
  let curOldZh = "";
  let curOldEn = "";
  for (const os of oldSegs) {
    if (os.kind === "god_words_block") {
      oldNarZhGroups.push(curOldZh);
      oldNarEnGroups.push(curOldEn);
      curOldZh = "";
      curOldEn = "";
    } else if (os.kind === "dialogue" || os.kind === "blue_idiom") {
      curOldZh += os.zhText;
      if (os.enText) curOldEn += (curOldEn ? " " : "") + os.enText;
    }
  }
  oldNarZhGroups.push(curOldZh);
  oldNarEnGroups.push(curOldEn);

  const units: MixedWorkUnit[] = [];
  let godIdx = 0;
  let si = 0;
  while (si < srcSegs.length) {
    const seg = srcSegs[si];
    if (seg.kind === "dialogue" || seg.kind === "blue_idiom") {
      let zhAcc = "";
      let enAcc = "";
      const idioms: string[] = [];
      while (si < srcSegs.length && (srcSegs[si].kind === "dialogue" || srcSegs[si].kind === "blue_idiom")) {
        const cur = srcSegs[si];
        zhAcc += cur.zhText;
        if (cur.enText) enAcc += (enAcc ? " " : "") + cur.enText;
        if (cur.kind === "blue_idiom") idioms.push(cur.zhText);
        si += 1;
      }
      units.push({
        kind: "narration_group",
        narIdx: godIdx,
        zhText: zhAcc,
        enText: enAcc,
        oldZhText: oldNarZhGroups[godIdx] ?? zhAcc,
        oldEnText: oldNarEnGroups[godIdx] ?? enAcc,
        blueIdiomsZh: idioms,
      });
      continue;
    }
    if (seg.kind === "god_words_block") {
      units.push({ kind: "god_words_block", godIdx, seg });
      godIdx += 1;
      si += 1;
      continue;
    }
    if (seg.kind === "citation") {
      units.push({ kind: "citation", seg });
    }
    si += 1;
  }
  return units;
}

function updateMixedGodWordsRow(opts: UpdateMixedGodWordsOpts): {
  targetAfter: string;
  targetRuns?: DocxRun[];
  chineseAfter?: string;
  chineseRuns?: DocxRun[];
  englishAfter?: string;
  englishRuns?: DocxRun[];
  nextScriptCursor: number;
  note: string;
  comment?: string;
} {
  const {
    oldRow,
    baseRow,
    mode,
    updateBible,
    activeScriptRows,
    nextRowAnchor,
    nextRowHasScriptureBeforeAnchor,
    catalog,
    enHtmlCatalog,
    rule,
    bodySz,
    citeSz,
    font,
    specialProfiles,
    baseEditorialHint,
    baseHasTruncation,
  } = opts;
  let cursor = opts.scriptCursor;
  const oldTarget = oldRow.cells[2]?.text ?? "";
  const units = buildMixedWorkUnits(oldRow, baseRow);
  const parsedOld = parseOldTargetCellIntoSlots(oldRow.cells[2]);
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);
  const noSpaceLang = /^(?:zh|ja|km|lo|my)/i.test(rule.langCode);

  const runs: DocxRun[] = [];
  const notes: string[] = [];
  const comments: string[] = [];
  if (baseEditorialHint) comments.push(baseEditorialHint);
  if (!catalog) {
    comments.push(
      baseHasTruncation
        ? "中英底稿含省略号截取，加载云端单篇后将按中英底稿自动截取替换"
        : "待加载云端单篇库后自动更新最新蓝色神话/摘自/诗歌/经文",
    );
  }

  const updatedZhNarMap = new Map<number, string>();
  const updatedEnNarMap = new Map<number, string>();
  const updatedZhGodMap = new Map<number, string>();
  const updatedEnGodMap = new Map<number, string>();
  const updatedZhCiteMap = new Map<number, string>();
  const updatedEnCiteMap = new Map<number, string>();
  let carryOverZhPrefix = "";
  let emittedMaxNarIdx = -1;
  let totalGodSeen = 0;
  let lastEmittedHadInlineCite = false;

  for (let ui = 0; ui < units.length; ui += 1) {
    const unit = units[ui];

    if (unit.kind === "narration_group") {
      const prevHadInlineCite = lastEmittedHadInlineCite;
      lastEmittedHadInlineCite = false;
      emittedMaxNarIdx = unit.narIdx;
      const oldNar = parsedOld.narrationChunks[unit.narIdx] ?? "";
      const refZh = unit.oldZhText || unit.zhText;
      const refEn = unit.oldEnText || unit.enText;

      if (mode === "dialogue_and_scripture" && activeScriptRows.length > 0 && refZh.trim()) {
        const hasGodAfterInRow = units.slice(ui + 1).some((x) => x.kind === "god_words_block");
        const nextNarInRow = units
          .slice(ui + 1)
          .find((x): x is Extract<MixedWorkUnit, { kind: "narration_group" }> => x.kind === "narration_group");
        const effectiveNextAnchor: DialogueAnchor | undefined = nextNarInRow
          ? { zh: nextNarInRow.oldZhText || nextNarInRow.zhText, en: nextNarInRow.oldEnText || nextNarInRow.enText }
          : nextRowAnchor;
        const hasScriptureImmediatelyAfter = hasGodAfterInRow ? true : nextRowHasScriptureBeforeAnchor;

        const nextUnit = units[ui + 1];
        const nextIsInlineBookTitle = Boolean(
          nextUnit?.kind === "god_words_block" &&
            (nextUnit.seg.prefixZh?.includes("《") || /^《[^》]+》$/.test((nextUnit.seg.bodyZh || nextUnit.seg.zhText || "").trim())) &&
            !nextUnit.seg.citationZh,
        );

        const alignZh = refZh.replace(/^[，,、\s]+/, "").trim() || refZh;
        const alignEn = refEn.replace(/^[.,;\s]+/, "").trim() || refEn;
        const aligned = alignBoundedDialogueSpan(alignZh, alignEn, activeScriptRows, cursor, {
          hasScriptureImmediatelyAfter: nextIsInlineBookTitle ? false : hasScriptureImmediatelyAfter,
          nextAnchor: effectiveNextAnchor,
          nextScriptureBody:
            !nextIsInlineBookTitle && nextUnit?.kind === "god_words_block"
              ? { zh: nextUnit.seg.bodyZh || "", en: nextUnit.seg.bodyEn || "" }
              : undefined,
        });

        if (aligned.rows.length > 0) {
          cursor = aligned.nextCursor;
          let newDlgZh = `${carryOverZhPrefix}${aligned.rows.map((r) => r.chinese).join("").trim()}`;
          carryOverZhPrefix = "";
          let newDlgEn = normalizeEnglishProseQuotes(
            aligned.rows.map((r) => r.english).join(" ").replace(/\s{2,}/g, " ").trim(),
          );
          let newDlgTgt = applyLanguageSpecialCleanup(
            joinTargetParts(
              aligned.rows.map((r) => r.targetLanguage),
              rule,
              aligned.rows.map((r) => r.english),
            ),
            rule.langCode,
          ).trim();

          // If the last matched script row spanned across an inline `《ArticleTitle》` OR combined intro + opening of `nextUnit` God's words in one cell, peel it!
          const lastSpanRow = aligned.rows[aligned.rows.length - 1];
          if (
            nextUnit?.kind === "god_words_block" &&
            nextUnit.seg.bodyZh &&
            lastSpanRow?.chinese.includes(nextUnit.seg.bodyZh.slice(0, Math.min(12, nextUnit.seg.bodyZh.length)))
          ) {
            if (nextIsInlineBookTitle && lastSpanRow.chinese.includes(nextUnit.seg.bodyZh)) {
              const escBodyZh = nextUnit.seg.bodyZh.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
              const mCrossZh = new RegExp(`《?${escBodyZh}》?([^《》]*)$`).exec(newDlgZh);
              if (mCrossZh && mCrossZh[1]) {
                carryOverZhPrefix = mCrossZh[1];
              }
              newDlgZh = newDlgZh.replace(new RegExp(`《?${escBodyZh}》?[^《》]*$`), "").trim();
              newDlgEn = newDlgEn.replace(/([:：]\s*)[“"«][^”"»]{1,120}[”"»]\s*[.]?\s*$/u, "$1").trim();
              newDlgTgt = newDlgTgt
                .replace(/([:：]\s*)(?:«[^»]{1,120}»|“[^”]{1,120}”|"[^"]{1,120}"|《[^》]{1,120}》)\s*[.。]?\s*$/u, "$1")
                .trim();
            } else if (!nextIsInlineBookTitle) {
              const godProbeZh = nextUnit.seg.bodyZh.slice(0, Math.min(10, nextUnit.seg.bodyZh.length));
              const gPosZh = newDlgZh.lastIndexOf(godProbeZh);
              if (gPosZh > 0) {
                newDlgZh = newDlgZh.slice(0, gPosZh).replace(/[“"«「『\s]+$/u, "").trim();
                newDlgEn = newDlgEn.replace(/([:：,]\s*)[“"«][\s\S]*$/u, "$1").trim();
                newDlgTgt = newDlgTgt.replace(/([:：,]\s*)(?:«|“|")[\s\S]*$/u, "$1").trim();
              }
            }
          }

          // Preserve closing quote at end of human speech/prayer if old narration closed it and subtitle omitted it
          const closeTrim = rule.doubleClose.trim();
          if (
            closeTrim &&
            oldNar.trimEnd().endsWith(closeTrim) &&
            newDlgTgt.includes(rule.doubleOpen.trim()) &&
            !newDlgTgt.endsWith(closeTrim)
          ) {
            newDlgTgt = `${newDlgTgt}${rule.doubleClose}`;
          }

          // Preserve leading bridge comma/semicolon after a preceding inline quote (e.g. `“……”，我赶紧找到...` where subtitle row starts without `，`)
          if (ui > 0 && units[ui - 1]?.kind === "god_words_block") {
            const leadZhBridge = /^([，,、；;]+)/.exec(refZh.trim())?.[1] ?? "";
            if (leadZhBridge && newDlgZh && !/^[，,、；;。！？!?]/.test(newDlgZh)) {
              newDlgZh = `${leadZhBridge}${newDlgZh}`;
            }
            const leadEnBridge = /^([,;]\s*)/.exec(refEn.trim())?.[1] ?? "";
            if (leadEnBridge && newDlgEn && !/^[,;.!?]/.test(newDlgEn)) {
              newDlgEn = `${leadEnBridge.trim()} ${newDlgEn}`;
            }
            const leadTgtBridge = /^([,，;；]\s*)/.exec(oldNar.trim())?.[1] ?? "";
            if (leadTgtBridge && newDlgTgt && !/^[,，;；.。!?！？]/.test(newDlgTgt)) {
              newDlgTgt = noSpaceLang ? `${leadTgtBridge.trim()}${newDlgTgt}` : `${leadTgtBridge.trim()} ${newDlgTgt}`;
            }
          }

          // Preserve quote-introducing colon when narration directly introduces an inline God's words quote without its own speaker prefix,
          // while the video subtitle script ended that line with a period (because "全能神说：" was a separate title card in the video)
          const nextHasSpeakerPrefix =
            nextUnit?.kind === "god_words_block" &&
            (Boolean(parsedOld.scriptureSlots[nextUnit.godIdx]?.speakerPrefix?.trim()) ||
              /(?:全能神说|神说|主耶稣说|Almighty God says|God says|The Lord Jesus says)/i.test(
                nextUnit.seg.prefixZh || "",
              ));
          if (
            nextUnit?.kind === "god_words_block" &&
            !nextIsInlineBookTitle &&
            !nextHasSpeakerPrefix
          ) {
            if (/[：:]\s*$/.test(refZh) && /[。.]\s*$/.test(newDlgZh)) {
              newDlgZh = newDlgZh.replace(/[。.]\s*$/, "：");
            }
            if (/:\s*$/.test(refEn) && /\.\s*$/.test(newDlgEn)) {
              newDlgEn = newDlgEn.replace(/\.\s*$/, ":");
            }
            if (/:\s*$/.test(oldNar) && /\.\s*$/.test(newDlgTgt)) {
              newDlgTgt = newDlgTgt.replace(/\.\s*$/, rule.langCode === "fr" ? " :" : ":");
            }
          }

          const zhNarChanged = Boolean(newDlgZh) && !sameTextModuloWhitespace(newDlgZh, refZh);
          const tgtNarChanged = Boolean(newDlgTgt) && !sameTextModuloWhitespace(newDlgTgt, oldNar);
          const baseEnAlsoDiffers = Boolean(unit.enText) && !sameTextModuloWhitespace(unit.enText, refEn);
          const enNarChanged =
            Boolean(newDlgEn) &&
            !sameTextModuloWhitespace(newDlgEn, refEn) &&
            (zhNarChanged || tgtNarChanged || baseEnAlsoDiffers);

          if (zhNarChanged) updatedZhNarMap.set(unit.narIdx, newDlgZh);
          if (enNarChanged) updatedEnNarMap.set(unit.narIdx, newDlgEn);

          if (tgtNarChanged || zhNarChanged || enNarChanged) {
            const emitTgt = tgtNarChanged ? newDlgTgt : oldNar.trim();
            if (emitTgt) {
              const needLeadSp = runs.length > 0 && !noSpaceLang && !/\s$/.test(runs[runs.length - 1].text);
              const leadSp = needLeadSp ? (rule.langCode === "th" && prevHadInlineCite ? "  " : " ") : "";
              const trailSp = hasGodAfterInRow && !noSpaceLang ? " " : "";
              pushNarrationRunsWithIdioms(
                runs,
                `${leadSp}${emitTgt}${trailSp}`,
                unit.blueIdiomsZh,
                catalog,
                bodySz,
                font,
              );
            }
            notes.push("台词已按新剧本更新");
            continue;
          }
        }
      }

      if (oldNar.trim()) {
        const cleanOldNar = oldNar.trim();
        const needLeadSp = runs.length > 0 && !noSpaceLang && !/\s$/.test(runs[runs.length - 1].text);
        const leadSp = needLeadSp ? (rule.langCode === "th" && prevHadInlineCite ? "  " : " ") : "";
        const hasGodAfterInRow = units.slice(ui + 1).some((x) => x.kind === "god_words_block");
        const trailSp = hasGodAfterInRow && !noSpaceLang ? " " : "";
        pushNarrationRunsWithIdioms(
          runs,
          `${leadSp}${cleanOldNar}${trailSp}`,
          unit.blueIdiomsZh,
          catalog,
          bodySz,
          font,
        );
      }
      continue;
    }

    if (unit.kind === "god_words_block") {
      lastEmittedHadInlineCite = false;
      const seg = unit.seg;
      const oldSlot = parsedOld.scriptureSlots[unit.godIdx];
      totalGodSeen = unit.godIdx + 1;

      const citeRaw = (seg.citationZh || seg.citationEn || "").trim();
      const oldCiteTrim = (oldSlot?.oldCitation || "").trim();
      const prevUnit = ui > 0 ? units[ui - 1] : undefined;
      const prevZhTail =
        prevUnit?.kind === "narration_group"
          ? (prevUnit.oldZhText || prevUnit.zhText || "").slice(-50)
          : "";
      const isBibleCiteStr = (s: string) =>
        Boolean(s) &&
        !/《话|The Word,\s*Vol|말씀이\s*육신|La\s*Parole|La\s*Palabra|พระวจนะฯ|Salita,\s*Bol/i.test(s) &&
        /\d+\s*[:：,]\s*\d+/.test(s);
      const prevMentionsBible =
        !citeRaw &&
        !oldCiteTrim &&
        /(?:《[^》]*(?:福音|使徒行传|启示录|创世记|出埃及记|诗篇|箴言|以赛亚书|耶利米书|但以理书|罗马书|哥林多|加拉太|以弗所|腓立比|歌罗西|帖撒罗尼迦|提摩太|希伯来书|雅各书|彼得前书|彼得后书|约翰一书)》[一二三四五六七八九十百\d]+章|圣经[^。！？\n]{0,20}记着)/.test(
          prevZhTail,
        ) &&
        !/(?:全能神|《话)/.test(prevZhTail);
      const isBibleBlock = isBibleCiteStr(citeRaw) || isBibleCiteStr(oldCiteTrim) || prevMentionsBible;
      const isInlineBookTitle = Boolean(
        (seg.prefixZh?.includes("《") || /^《[^》]+》$/.test((seg.bodyZh || seg.zhText || "").trim())) && !citeRaw && !isBibleBlock,
      );

      if (mode === "dialogue_and_scripture" && activeScriptRows.length > 0 && !isInlineBookTitle) {
        cursor = advanceScriptCursorPastScripture(
          activeScriptRows,
          cursor,
          seg.bodyZh || seg.zhText || "",
          seg.bodyEn || seg.enText || "",
        );
      }

      if (isBibleBlock && !updateBible && oldSlot) {
        if (runs.length > 0 && !noSpaceLang && !/\s$/.test(runs[runs.length - 1].text)) {
          runs[runs.length - 1].text += " ";
        }
        if (oldSlot.speakerPrefix) {
          runs.push({ text: oldSlot.speakerPrefix, color: "0000FF", bold: false, szHalfPt: bodySz, font });
        }
        if (oldSlot.openWrapper) {
          runs.push({ text: oldSlot.openWrapper, color: "0000FF", bold: false, szHalfPt: bodySz, font });
        }
        pushStyledScriptureBodyRuns(runs, oldSlot.body, bodySz, citeSz, font, noSpaceLang);
        const pChar = rule.sentencePeriodChar ?? ".";
        const closePart = `${oldSlot.hadPeriodInsideCloseQuote && pChar ? pChar : ""}${oldSlot.closeWrapper || ""}`;
        const spBeforeCite = oldSlot.oldCitation && !noSpaceLang && rule.langCode !== "ko" ? " " : "";
        if (closePart || spBeforeCite) {
          runs.push({
            text: `${closePart}${spBeforeCite}`,
            color: "0000FF",
            bold: false,
            szHalfPt: bodySz,
            font,
          });
        }
        if (oldSlot.oldCitation) {
          runs.push({ text: oldSlot.oldCitation, color: "0000FF", bold: false, szHalfPt: citeSz, font });
          lastEmittedHadInlineCite = true;
        }
        if (oldSlot.hadPeriodAfterCitationOrQuote && pChar) {
          runs.push({
            text: pChar,
            ...(oldSlot.hadBlackPeriodAfterQuote ? {} : { color: "0000FF" }),
            bold: false,
            szHalfPt: bodySz,
            font,
          });
        }
        notes.push("未勾选同时更新圣经章节：保留旧稿经文");
        continue;
      }

      let updatedBody = "";
      let updatedInlineCite = "";

      if (catalog) {
        if (isBibleBlock) {
          const bRes = lookupBibleInCatalog(
            `${seg.bodyZh || ""} ${citeRaw}`,
            `${seg.bodyEn || ""} ${seg.citationEn || ""}`,
            catalog,
            specialProfiles,
          );
          if (bRes.found && bRes.targetText) {
            updatedBody = stripOuterDoubleQuotes(bRes.targetText).trim();
            if (bRes.targetCitationRef && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(bRes.targetCitationRef))) {
              updatedInlineCite = bRes.targetCitationRef;
            } else if (oldSlot?.oldCitation) {
              updatedInlineCite = oldSlot.oldCitation;
            }
            notes.push(bRes.note);
            if (bRes.comment) comments.push(bRes.comment);
          }
        } else if (isInlineBookTitle) {
          // Inline `《ArticleTitle》` / `《HymnTitle》` -> check `oldSlot.body` first if already localized, else `catalog.articles` / `catalog.hymns`
          const artEntry = findArticleInCatalog(catalog.articles, seg.zhText, seg.bodyZh, seg.bodyEn);
          const hymRes = !artEntry ? lookupHymnTitleInCatalog(seg.bodyZh || seg.zhText, seg.bodyEn || "", catalog, rule) : null;
          if (oldSlot?.body?.trim() && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(oldSlot.body))) {
            updatedBody = oldSlot.body.trim();
          } else if (artEntry?.targetTitle) {
            updatedBody = stripOuterDoubleQuotes(artEntry.targetTitle).trim();
            notes.push(`已匹配篇名《${artEntry.zhTitle}》`);
          } else if (hymRes?.found && hymRes.targetText) {
            updatedBody = stripOuterDoubleQuotes(hymRes.targetText).trim();
            notes.push(hymRes.note);
          } else {
            const gRes = lookupGodWordsInCatalog(seg.bodyZh || "", seg.bodyEn || "", catalog, rule, specialProfiles);
            if (gRes.found && gRes.targetText) updatedBody = stripOuterDoubleQuotes(gRes.targetText).trim();
          }
        } else {
          const gRes = lookupGodWordsInCatalog(
            seg.bodyZh || "",
            seg.bodyEn || "",
            catalog,
            rule,
            specialProfiles,
            citeRaw || undefined,
          );
          if (gRes.found && gRes.targetText) {
            updatedBody = stripOuterDoubleQuotes(gRes.targetText).trim();
            notes.push(gRes.note);
            if (gRes.comment) comments.push(gRes.comment);

            // Sync Chinese & English blue God's words to canonical single-article text (unless explicit editorial pronoun comment overrides)
            const hasExplicitPronounComment = /^中英底稿批注：[\s\S]*(?:人称|改主语|主语|pronoun)/i.test(baseEditorialHint);
            if (!hasExplicitPronounComment) {
              if (gRes.chineseText) {
                let canonZh = stripOuterDoubleQuotes(gRes.chineseText).trim();
                canonZh = normalizeBlockInnerQuotes([canonZh], ZH_INNER_QUOTE_RULE)[0] ?? canonZh;
                if (canonZh && !sameTextModuloWhitespace(canonZh, seg.bodyZh || "")) {
                  updatedZhGodMap.set(unit.godIdx, canonZh);
                }
              }
              let canonEnCandidate = gRes.englishText ? stripOuterDoubleQuotes(gRes.englishText).trim() : "";
              if (!canonEnCandidate && enHtmlCatalog) {
                const enHtmlRes = lookupGodWordsInCatalog(
                  seg.bodyZh || "",
                  seg.bodyEn || "",
                  enHtmlCatalog,
                  resolvePunctuationRule("英文"),
                  specialProfiles,
                  citeRaw || undefined,
                );
                if (enHtmlRes.found && enHtmlRes.targetText) {
                  canonEnCandidate = stripOuterDoubleQuotes(enHtmlRes.targetText).trim();
                }
              }
              if (canonEnCandidate) {
                let canonEn = normalizeEnglishProseQuotes(canonEnCandidate);
                canonEn = normalizeBlockInnerQuotes([canonEn], EN_CURLY_QUOTE_RULE)[0] ?? canonEn;
                if (canonEn && !sameTextModuloWhitespace(canonEn, seg.bodyEn || "")) {
                  updatedEnGodMap.set(unit.godIdx, canonEn);
                }
              }
            }
          } else {
            comments.push("单篇库未精准匹配此段神话首尾，已保留旧稿原文，请人工核对摘取");
          }
        }
      }

      if (updatedBody) {
        const subjRes = applySubjectModificationFromOld(
          updatedBody,
          oldSlot?.body,
          baseEditorialHint,
          seg.bodyZh || "",
          seg.bodyEn || "",
        );
        updatedBody = subjRes.body;
        if (subjRes.appliedComment) comments.push(subjRes.appliedComment);
        updatedBody = normalizeBlockInnerQuotes([updatedBody], rule)[0] ?? updatedBody;
        updatedBody = applyLanguageSpecialCleanup(updatedBody, rule.langCode, { isGodWords: true }).trim();
      } else {
        updatedBody = (oldSlot?.body || "").trim();
      }

      if (!updatedInlineCite && citeRaw) {
        const fmtCite = catalog ? formatArticleCitation(citeRaw, "citation", catalog, rule, false) : "";
        const isValidTranslatedCite = Boolean(
          fmtCite &&
            !fmtCite.includes("[待") &&
            (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(fmtCite)),
        );
        updatedInlineCite = isValidTranslatedCite
          ? fmtCite.replace(/\.\s*$/, "").trim()
          : (oldSlot?.oldCitation || "").replace(/\.\s*$/, "").trim();

        // Sync Col 0 (Chinese) and Col 1 (English) inline citations to catalog's canonical article title when updated
        if (catalog) {
          const matchedArt = findArticleInCatalog(catalog.articles, citeRaw, seg.citationZh || "", seg.citationEn || "");
          if (matchedArt) {
            const canonZhCite = (matchedArt.zhBracketCite || "").trim();
            if (canonZhCite.startsWith("《") && seg.citationZh && canonZhCite !== seg.citationZh.trim()) {
              updatedZhCiteMap.set(unit.godIdx, canonZhCite);
            }
            const rawEnTitle = normalizeEnglishProseQuotes((matchedArt.enTitle || "").trim().replace(/\.\s*$/, ""));
            const curEnCite = (seg.citationEn || oldSlot?.oldCitation || "").trim();
            if (rawEnTitle && curEnCite) {
              let canonEnCite = "";
              if (/^\(The Word,/i.test(rawEnTitle)) {
                canonEnCite = rawEnTitle;
              } else if (!/^[（(]/.test(rawEnTitle)) {
                const mEnLead = /^(\(The Word,\s*Vol\.\s*\d+\.(?:\s*[^.)]+\.)\s*)([^.)]+)(\))$/i.exec(curEnCite);
                if (mEnLead) canonEnCite = `${mEnLead[1]}${rawEnTitle}${mEnLead[3]}`;
              }
              if (canonEnCite && canonEnCite !== curEnCite) {
                updatedEnCiteMap.set(unit.godIdx, canonEnCite);
                if (rule.langCode === "en" && (!isValidTranslatedCite || updatedInlineCite === (oldSlot?.oldCitation || "").replace(/\.\s*$/, "").trim())) {
                  updatedInlineCite = canonEnCite;
                }
              }
            }
          }
        }
      }

      // Ensure space before consecutive second quote when no narration intervened (e.g. `. « `)
      if (runs.length > 0 && !noSpaceLang && !/\s$/.test(runs[runs.length - 1].text)) {
        runs[runs.length - 1].text += " ";
      }

      const spkPrefix =
        rule.langCode === "ko" && oldSlot?.speakerPrefix
          ? oldSlot.speakerPrefix
              .replace(/전능하신\s*하나님이\s*말씀하셨다\.?(\s*)$/, "전능하신 하나님께서 말씀하셨습니다.$1")
              .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\.?(\s*)$/, "하나님께서 말씀하셨습니다.$1")
          : oldSlot?.speakerPrefix || "";
      const useBookAngleBrackets =
        isInlineBookTitle &&
        (oldSlot?.openWrapper === "≪" ||
          oldSlot?.openWrapper === "《" ||
          (rule.langCode === "ko" && /^《[^》]+》$/.test((seg.zhText || "").trim())));
      if (useBookAngleBrackets && updatedBody) {
        updatedBody = updatedBody.replace(/^[≪《“"『「\s]+|[≫》”"』」\s]+$/gu, "").trim();
      }
      const hasInlineCite = Boolean(updatedInlineCite);
      const useBoxedKoCite = hasInlineCite && !(rule.langCode === "ko" && isBibleBlock);
      const openQuote = useBookAngleBrackets
        ? oldSlot?.openWrapper === "《"
          ? "《"
          : "≪"
        : (!useBoxedKoCite && rule.noCitationDoubleOpen ? rule.noCitationDoubleOpen : rule.doubleOpen) || "“";
      const closeQ = useBookAngleBrackets
        ? oldSlot?.closeWrapper === "》"
          ? "》"
          : "≫"
        : (!useBoxedKoCite && rule.noCitationDoubleClose ? rule.noCitationDoubleClose : rule.doubleClose) || "”";
      const pChar = getSafePeriodChar(rule);
      const endsQuestionOrBang = /[!?！？…]$/u.test(updatedBody);

      let bodyFinal = updatedBody;
      let closingText = closeQ;
      let trailingAfterCite = "";
      let blackPeriodAfterClose = false;

      if (updatedInlineCite) {
        const keepInsideWithCite = Boolean(rule.periodInsideQuoteNotAfterCitation);
        if (keepInsideWithCite) {
          if (!endsQuestionOrBang && !bodyFinal.endsWith(pChar)) {
            bodyFinal = `${bodyFinal}${pChar}`;
          }
        } else {
          if (!endsQuestionOrBang) {
            bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
          }
          if (pChar) {
            trailingAfterCite = pChar;
          }
        }
        closingText = noSpaceLang || rule.langCode === "ko" ? closeQ : `${closeQ} `;
      } else {
        const sourceHadPeriodInside =
          !endsQuestionOrBang &&
          (Boolean(oldSlot?.hadPeriodInsideCloseQuote) ||
            (!isInlineBookTitle &&
              (rule.periodMode === "inside" || rule.periodMode === "sentence_inside_phrase_outside") &&
              (/[。.]\s*[”"»“]?$/u.test((seg.zhText || "").trim()) ||
                /[.]\s*[”"»“]?$/u.test((seg.enText || "").trim()))));
        if (sourceHadPeriodInside) {
          if (oldSlot?.hadPeriodInsideCloseQuote) {
            // Keep period non-bold right before ` »` to match reference run styling (`R5 Slot 0`)
            bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
            closingText = `${pChar}${closeQ}`;
          } else if (!bodyFinal.endsWith(pChar)) {
            bodyFinal = `${bodyFinal}${pChar}`;
          }
        } else if (
          (rule.periodMode === "outside" || rule.periodMode === "sentence_inside_phrase_outside") &&
          Boolean(oldSlot?.hadPeriodAfterCitationOrQuote)
        ) {
          if (!endsQuestionOrBang) {
            bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
          }
          if (oldSlot?.hadBlackPeriodAfterQuote) {
            blackPeriodAfterClose = true;
          } else {
            closingText = `${closeQ}${pChar}`;
          }
        }
      }

      if (spkPrefix) {
        runs.push({ text: spkPrefix, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      }
      runs.push({ text: openQuote, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      pushStyledScriptureBodyRuns(runs, bodyFinal, bodySz, citeSz, font, noSpaceLang);
      runs.push({ text: closingText, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      if (blackPeriodAfterClose && pChar) {
        runs.push({ text: pChar, bold: false, szHalfPt: bodySz, font });
      }

      if (updatedInlineCite) {
        runs.push({ text: updatedInlineCite, color: "0000FF", bold: false, szHalfPt: citeSz, font });
        const nextUnitAfterGod = units[ui + 1];
        const isKoConsecutiveCite =
          rule.langCode === "ko" &&
          useBoxedKoCite &&
          Boolean(
            nextUnitAfterGod?.kind === "god_words_block" ||
              (nextUnitAfterGod?.kind === "narration_group" &&
                /^[，,、;\s]*$/.test(nextUnitAfterGod.zhText) &&
                units[ui + 2]?.kind === "god_words_block"),
          );
        if (isKoConsecutiveCite) {
          runs.push({ text: ", ", bold: false, szHalfPt: bodySz, font });
        } else if (trailingAfterCite) {
          runs.push({ text: trailingAfterCite, color: "0000FF", bold: false, szHalfPt: bodySz, font });
        }
        lastEmittedHadInlineCite = true;
      }
      continue;
    }

    if (unit.kind === "citation" && unit.seg.citationZh && catalog) {
      lastEmittedHadInlineCite = false;
      const fmtCite = formatArticleCitation(unit.seg.citationZh, "citation", catalog, rule, false);
      const valid = Boolean(fmtCite && !fmtCite.includes("[待") && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(fmtCite)));
      if (valid) {
        runs.push({
          text: fmtCite,
          color: "0000FF",
          bold: false,
          szHalfPt: citeSz,
          font,
        });
      }
    }
  }

  // Emit any remaining unemitted trailing narration chunks after the last `god_words_block`
  const trailStartIdx = Math.max(emittedMaxNarIdx + 1, totalGodSeen);
  const remainingTailChunks = parsedOld.narrationChunks
    .slice(trailStartIdx)
    .map((c) => c.trim())
    .filter(Boolean);
  if (remainingTailChunks.length > 0) {
    const tailNar = remainingTailChunks.join(noSpaceLang ? "" : " ");
    const needLeadSp = runs.length > 0 && !noSpaceLang && !/\s$/.test(runs[runs.length - 1].text);
    const leadSp = needLeadSp ? (rule.langCode === "th" && lastEmittedHadInlineCite ? "  " : " ") : "";
    runs.push({
      text: `${leadSp}${tailNar}`,
      bold: false,
      szHalfPt: bodySz,
      font,
    });
  }

  const targetAfter = applyLanguageSpecialCleanup(
    runs.map((r) => r.text).join("").trim(),
    rule.langCode,
  );
  const unchanged =
    targetAfter === oldTarget.trim() && cellRunsStyleMatchesCanonical(oldRow.cells[2], runs, bodySz);

  const baseOrOldZhCell = mode === "scripture_only" && baseRow ? baseRow.cells[0] : oldRow.cells[0];
  const baseOrOldEnCell = mode === "scripture_only" && baseRow ? baseRow.cells[1] : oldRow.cells[1];

  const zhColUpdated = replaceNarrationGroupsInSourceCell(
    baseOrOldZhCell,
    updatedZhNarMap,
    updatedZhGodMap,
    "宋体",
    baseOrOldZhCell?.maxSzHalfPt || 24,
    21,
    false,
    updatedZhCiteMap,
  );
  const enColUpdated = replaceNarrationGroupsInSourceCell(
    baseOrOldEnCell,
    updatedEnNarMap,
    updatedEnGodMap,
    "Times New Roman",
    baseOrOldEnCell?.maxSzHalfPt || 24,
    21,
    true,
    updatedEnCiteMap,
  );

  return {
    targetAfter: targetAfter || oldTarget,
    ...(unchanged ? {} : { targetRuns: runs }),
    ...(zhColUpdated ? { chineseAfter: zhColUpdated.text, chineseRuns: zhColUpdated.runs } : {}),
    ...(enColUpdated ? { englishAfter: enColUpdated.text, englishRuns: enColUpdated.runs } : {}),
    nextScriptCursor: cursor,
    note:
      notes.length > 0
        ? [...new Set(notes)].join(" · ")
        : !catalog
          ? "离线模式：已保留蓝色神话与摘自槽位，加载云端库后可自动替换最新译文"
          : unchanged
            ? "经核对与最新单篇及摘自一致"
            : "已更新段内蓝色神话、摘自或规范字号样式",
    ...(comments.length > 0 ? { comment: [...new Set(comments)].join("；") } : {}),
  };
}
