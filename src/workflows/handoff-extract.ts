export interface QuotedPassageForAi {
  zh: string;
  en: string;
  citationHint?: string;
  isBible?: boolean;
}
import type { ArticleParagraph, IdiomEntry, LanguageCatalog } from "../catalog/catalog-types";
import {
  formatHandoffOutputName,
  resolveDefaultHandoffPrefix,
  resolveHandoffSpecialProxyNote,
} from "../catalog/handoff-presets";
import { resolvePunctuationRule } from "../catalog/lang-presets";
import type { LanguageSpecialRuleProfile } from "../catalog/special-rules";
import { applyLanguageSpecialCleanup } from "../catalog/special-rules";
import { stripOuterDoubleQuotes } from "../engine/punctuation";
import { matchBestParagraphSpan, normMatchKey } from "../engine/text-matcher";
import type { PunctuationRule } from "../types/domain";
import {
  type RichHandoffSourceScript,
  buildBuiltinFallbackHandoffTemplateXlsx,
  extractBlueSpansFromCell,
  mergeHandoffIntoTemplateXlsx,
} from "../xlsx/handoff-xlsx";
import {
  cropTrilingualParagraphToQuoteBoundaries,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnLineInCatalog,
} from "./shared-helpers";
import type { WorkflowRowStatus } from "./types";

export interface ScannedBlueSpanItem {
  zhSpan: string;
  enSpan: string;
  /** Surrounding full cell + adjacent blue context when a quote spans 2 subtitle lines */
  contextZh: string;
  contextEn: string;
  hintCategory: "idiom" | "bible" | "god_words" | "hymn" | "auto";
  citationHint?: string;
}

export interface ScannedHandoffTaskRow {
  /** 0-based index into `sourceScript.rows` (`>= 2`, i.e. Excel Row `rowIndex + 1`) */
  rowIndex: number;
  excelRowNumber: number;
  lineNumber: string;
  kind: "blue_excerpt" | "proxy_template";
  chineseFull: string;
  englishFull: string;
  originalNote: string;
  filterText: string;
  blueItems: ScannedBlueSpanItem[];
}

export interface ScannedHandoffSource {
  script: RichHandoffSourceScript;
  tasks: ScannedHandoffTaskRow[];
  /** Deduplicated citation hints (`《...》`) across the script so matching single-articles can be preloaded */
  articleHints: string[];
  /** Non-idiom passages (or half-idioms) eligible for Gemini AI sub-clause alignment */
  passagesForAi: QuotedPassageForAi[];
}

export interface HandoffEvaluatedRow {
  rowIndex: number;
  excelRowNumber: number;
  lineNumber: string;
  kind: "blue_excerpt" | "proxy_template";
  status: WorkflowRowStatus;
  chineseFull: string;
  englishFull: string;
  blueSpansZh: string[];
  originalNote: string;
  extractedLines: string[];
  noteAfter: string;
  sourceSummary: string;
}

export interface HandoffLanguageTargetInput {
  langName: string;
  rule?: PunctuationRule;
  langPrefix?: string;
  templateXlsxBytes?: Uint8Array;
  templateCloudUrl?: string;
  specialProxyOverride?: string;
  catalog?: LanguageCatalog;
  specialProfiles?: LanguageSpecialRuleProfile[];
}

export interface HandoffGeneratedWorkbook {
  key: string;
  scriptId: string;
  sourceName: string;
  langName: string;
  langCode: string;
  langPrefix: string;
  cloudTitle: string;
  localFileName: string;
  h1Text: string;
  f3EnglishTitle: string;
  e3ChineseTitle: string;
  sourceScript: RichHandoffSourceScript;
  templateCloudUrl?: string;
  templateXlsxBytes: Uint8Array;
  evaluatedRows: HandoffEvaluatedRow[];
  updatedNotesByRowIndex: Map<number, string>;
  stats: {
    totalActionRows: number;
    matchedCount: number;
    warningCount: number;
    missingCount: number;
  };
  deliveredCloudUrl?: string;
}

export interface HandoffBatchRunResult {
  dateYmd: string;
  workbooks: HandoffGeneratedWorkbook[];
}

const MULTI_QUOTED_ITEMS_RE =
  /“[^”]+”|‘[^’]+’|"[^"]+"|«[^»]+»|《[^》]+》/gu;

/**
 * Splits a contiguous blue text run into individual items when 2+ back-to-back quoted phrases
 * are styled in a single blue run (e.g. `“事不关己，高高挂起”“多一事不如少一事”`).
 */
export function splitBlueSpanIntoIndividualItems(rawSpan: string): string[] {
  const trimmed = (rawSpan || "").trim();
  if (!trimmed) return [];
  const matches = [...trimmed.matchAll(MULTI_QUOTED_ITEMS_RE)].map((m) => m[0].trim());
  if (matches.length >= 2) {
    const remainder = trimmed
      .replace(MULTI_QUOTED_ITEMS_RE, "")
      .replace(/[\s,，、;；/]+/g, "");
    if (remainder.length === 0) {
      return matches;
    }
  }
  return [trimmed];
}

function stripSurroundingQuotesAndPunct(raw: string): string {
  return (raw || "")
    .trim()
    .replace(/^[“"‘'«„「『]+/, "")
    .replace(/[,，.。;；!！?？]*[”"’'»“」』]+[,，.。;；!！?？]*$/, "")
    .replace(/^[,，、\s]+|[,，、\s]+$/g, "")
    .trim();
}

function detectCategoryFromFilterAndText(
  filterText: string,
  remarkText: string,
  zhSpan: string,
  enSpan: string,
): ScannedBlueSpanItem["hintCategory"] {
  const meta = `${filterText} ${remarkText}`;
  if (/俗语|毒素|谚语|成语|哲学|法则/.test(meta)) return "idiom";
  if (/圣经|经文/.test(meta) || /\d+\s*[:：]\s*\d+/.test(`${zhSpan} ${enSpan} ${meta}`)) return "bible";
  if (/诗歌|歌词/.test(meta)) return "hymn";
  if (/神话|神的话|选段|卷[一二三四五六七八九十\d]|座谈纪要|神的显现|揭示敌基督/.test(meta)) return "god_words";
  return "auto";
}

/**
 * Phase 1 (runs ONCE per source Chinese-English script, shared across all M target languages):
 * Scans `Script` rows `3..N`, skipping all `No need to translate` rows, and collects:
 * - Row 5 / `代讲字幕` special proxy template rows
 * - All dialogue rows containing inline blue text spans in Column E (`Chinese`) or Column F (`English`)
 */
export function scanSourceScriptForHandoff(script: RichHandoffSourceScript): ScannedHandoffSource {
  const tasks: ScannedHandoffTaskRow[] = [];
  const articleHintsSet = new Set<string>();
  const passagesForAi: QuotedPassageForAi[] = [];
  const r1Remark = script.rows[0]?.[8]?.text ?? "";

  // Collect all book/article hints mentioned anywhere in J (`筛选列`) across the script
  // so if a narrator quotes a half-sentence from an article cited 5 rows earlier, that article is already preloaded!
  let lastSeenArticleHint = "";
  for (let rIdx = 2; rIdx < script.rows.length; rIdx += 1) {
    const jText = (script.rows[rIdx]?.[9]?.text ?? "").trim();
    const eText = (script.rows[rIdx]?.[4]?.text ?? "").trim();
    for (const src of [jText, eText]) {
      for (const m of src.matchAll(/《[^》]+》/g)) {
        articleHintsSet.add(m[0]);
      }
      if (jText && /・|卷[一二三四五六七八九十\d]|座谈纪要|神的显现|揭示敌基督|追求真理/.test(jText)) {
        articleHintsSet.add(jText.includes("《") ? jText : `《${jText}》`);
      }
    }
  }

  for (let rIdx = 2; rIdx < script.rows.length; rIdx += 1) {
    const row = script.rows[rIdx] || [];
    const excelRowNumber = rIdx + 1;
    const lineNum = (row[0]?.text ?? "").trim();
    const eCell = row[4];
    const fCell = row[5];
    const gText = (row[6]?.text ?? "").trim();
    const hText = (row[7]?.text ?? "").trim();
    const iText = (row[8]?.text ?? "").trim();
    const jText = (row[9]?.text ?? "").trim();

    if (jText && /・|卷[一二三四五六七八九十\d]|座谈纪要|神的显现|揭示敌基督|追求真理/.test(jText)) {
      lastSeenArticleHint = jText;
    }

    // Rule 1: Skip any row marked "No need to translate" in Column G
    if (/no\s*need\s*to\s*translate/i.test(gText)) {
      continue;
    }

    // Rule 2: Check for Special Proxy Subtitle row (`代讲字幕` / `XX 目标语言的模版`)
    const isProxyRow =
      /代讲字幕/.test(jText) ||
      /XX\s*目标语言的模[版板]/i.test(hText) ||
      (excelRowNumber <= 6 && /Please\s+use\s+the\s+provided\s+template\s+and\s+change\s+the\s+people/i.test(hText));
    if (isProxyRow) {
      tasks.push({
        rowIndex: rIdx,
        excelRowNumber,
        lineNumber: lineNum,
        kind: "proxy_template",
        chineseFull: eCell?.text ?? "",
        englishFull: fCell?.text ?? "",
        originalNote: hText,
        filterText: jText,
        blueItems: [],
      });
      continue;
    }

    // Rule 3: Detect inline blue text spans in Column E (Chinese) or Column F (English)
    const rawBlueZh = extractBlueSpansFromCell(eCell);
    const rawBlueEn = extractBlueSpansFromCell(fCell);
    if (rawBlueZh.length === 0 && rawBlueEn.length === 0) {
      continue;
    }

    const splitZh = rawBlueZh.flatMap(splitBlueSpanIntoIndividualItems);
    const splitEn = rawBlueEn.flatMap(splitBlueSpanIntoIndividualItems);
    const count = Math.max(splitZh.length, splitEn.length);

    // Build 2-row blue context in case a single quote was broken across Row rIdx and Row rIdx +/- 1
    const prevBlueZh =
      rIdx > 2 && !/no\s*need\s*to\s*translate/i.test(script.rows[rIdx - 1]?.[6]?.text ?? "")
        ? extractBlueSpansFromCell(script.rows[rIdx - 1]?.[4]).join("")
        : "";
    const nextBlueZh =
      rIdx + 1 < script.rows.length && !/no\s*need\s*to\s*translate/i.test(script.rows[rIdx + 1]?.[6]?.text ?? "")
        ? extractBlueSpansFromCell(script.rows[rIdx + 1]?.[4]).join("")
        : "";
    const prevBlueEn =
      rIdx > 2 && !/no\s*need\s*to\s*translate/i.test(script.rows[rIdx - 1]?.[6]?.text ?? "")
        ? extractBlueSpansFromCell(script.rows[rIdx - 1]?.[5]).join(" ")
        : "";
    const nextBlueEn =
      rIdx + 1 < script.rows.length && !/no\s*need\s*to\s*translate/i.test(script.rows[rIdx + 1]?.[6]?.text ?? "")
        ? extractBlueSpansFromCell(script.rows[rIdx + 1]?.[5]).join(" ")
        : "";

    const lineHintInR1 =
      lineNum && new RegExp(`Line\\s*${lineNum.replace(/\\.0$/, "")}\\b[^\\n]*`, "i").exec(r1Remark)?.[0] || "";

    const blueItems: ScannedBlueSpanItem[] = [];
    for (let k = 0; k < count; k += 1) {
      const zRaw = splitZh[k] ?? (splitZh.length === 1 ? splitZh[0] : "");
      const eRaw = splitEn[k] ?? (splitEn.length === 1 ? splitEn[0] : "");
      const cleanZ = stripSurroundingQuotesAndPunct(zRaw);
      const cleanE = stripSurroundingQuotesAndPunct(eRaw);
      if (!cleanZ && !cleanE) continue;

      const cat = detectCategoryFromFilterAndText(jText, `${iText} ${lineHintInR1}`, cleanZ, cleanE);
      const citeHint =
        (/・|卷|《/.test(jText) ? jText : "") ||
        (cat === "god_words" || cat === "auto" ? lastSeenArticleHint : "");

      blueItems.push({
        zhSpan: cleanZ,
        enSpan: cleanE,
        contextZh: `${prevBlueZh}${zRaw}${nextBlueZh}`.trim(),
        contextEn: `${prevBlueEn} ${eRaw} ${nextBlueEn}`.trim(),
        hintCategory: cat,
        ...(citeHint ? { citationHint: citeHint } : {}),
      });

      if (cat !== "idiom") {
        passagesForAi.push({
          zh: cleanZ,
          en: cleanE,
          ...(citeHint ? { citationHint: citeHint } : {}),
          isBible: cat === "bible",
        });
      }
    }

    if (blueItems.length > 0) {
      tasks.push({
        rowIndex: rIdx,
        excelRowNumber,
        lineNumber: lineNum,
        kind: "blue_excerpt",
        chineseFull: eCell?.text ?? "",
        englishFull: fCell?.text ?? "",
        originalNote: hText,
        filterText: jText,
        blueItems,
      });
    }
  }

  return {
    script,
    tasks,
    articleHints: [...articleHintsSet],
    passagesForAi,
  };
}

/**
 * Deterministic sub-clause cropper for half-sentences / half-idioms (e.g. when Chinese `E` only quotes
 * `"人不为己"` or `"天诛地灭"` out of `"人不为己，天诛地灭"`, or one clause of a multi-clause sentence).
 */
export function cropHalfClauseToChineseAlignment(
  fullTarget: string,
  fullEn: string,
  fullZh: string,
  quotedEn: string,
  quotedZh: string,
  rule: PunctuationRule,
): string {
  const cropped = cropTrilingualParagraphToQuoteBoundaries(
    fullTarget,
    fullEn,
    fullZh,
    quotedEn,
    quotedZh,
  ).target.trim();

  const kFullZh = normMatchKey(fullZh);
  const kQuoteZh = normMatchKey(quotedZh);
  if (!kFullZh || !kQuoteZh || kQuoteZh.length >= kFullZh.length * 0.82) {
    return applyLanguageSpecialCleanup(stripOuterDoubleQuotes(cropped), rule.langCode);
  }

  // If `cropped` is still the full multi-clause sentence while `quotedZh` is strictly one sub-clause (< 75% of `fullZh`),
  // split `fullZh` and `cropped` by major clause delimiters (`[,，;；—–:]`) and slice the exact matching clause range!
  const kCroppedTgt = normMatchKey(cropped);
  const kFullTgt = normMatchKey(fullTarget);
  if (kCroppedTgt === kFullTgt) {
    const zhClauses = fullZh.split(/[,，;；—–：:]+/).map((c) => c.trim()).filter(Boolean);
    const tgtClauses = cropped.split(/[,，;；—–:]+/).map((c) => c.trim()).filter(Boolean);
    if (zhClauses.length >= 2 && tgtClauses.length >= 2) {
      let startClause = -1;
      let endClause = -1;
      for (let ci = 0; ci < zhClauses.length; ci += 1) {
        const ck = normMatchKey(zhClauses[ci]);
        if (!ck) continue;
        if (kQuoteZh.includes(ck) || ck.includes(kQuoteZh)) {
          if (startClause < 0) startClause = ci;
          endClause = ci;
        }
      }
      if (startClause >= 0 && endClause >= startClause && (startClause > 0 || endClause < zhClauses.length - 1)) {
        const tStart = Math.min(
          tgtClauses.length - 1,
          Math.round((startClause / zhClauses.length) * tgtClauses.length),
        );
        const tEnd = Math.max(
          tStart,
          Math.min(
            tgtClauses.length - 1,
            Math.round(((endClause + 1) / zhClauses.length) * tgtClauses.length) - 1,
          ),
        );
        // Extract original delimiter spacing from `cropped` between `tgtClauses[tStart..tEnd]`
        const firstTok = tgtClauses[tStart];
        const lastTok = tgtClauses[tEnd];
        const p1 = cropped.indexOf(firstTok);
        const p2 = cropped.lastIndexOf(lastTok);
        if (p1 >= 0 && p2 >= p1) {
          const sliced = cropped.slice(p1, p2 + lastTok.length).trim();
          if (sliced.length >= 2) {
            return applyLanguageSpecialCleanup(stripOuterDoubleQuotes(sliced), rule.langCode);
          }
        }
      }
    }
  }

  return applyLanguageSpecialCleanup(stripOuterDoubleQuotes(cropped), rule.langCode);
}

function lookupIdiomAligned(
  item: ScannedBlueSpanItem,
  idioms: IdiomEntry[],
  rule: PunctuationRule,
  aiCache?: LanguageCatalog["aiVerifiedExcerpts"],
): { found: boolean; text: string; source: string; isHalf?: boolean } {
  if (idioms.length === 0) return { found: false, text: "", source: "" };
  const kZh = normMatchKey(item.zhSpan);
  const kEn = normMatchKey(item.enSpan);

  // 1. Exact Chinese or English idiom match
  for (const id of idioms) {
    if (!id.targetText?.trim()) continue;
    if (kZh && id.zhVariants.some((v) => normMatchKey(v) === kZh)) {
      return {
        found: true,
        text: applyLanguageSpecialCleanup(stripOuterDoubleQuotes(id.targetText.trim()), rule.langCode),
        source: `俗语表「${item.zhSpan}」`,
      };
    }
    if (kEn && kEn.length >= 8 && id.enVariants.some((v) => normMatchKey(v) === kEn)) {
      return {
        found: true,
        text: applyLanguageSpecialCleanup(stripOuterDoubleQuotes(id.targetText.trim()), rule.langCode),
        source: `俗语表「${item.zhSpan || item.enSpan}」`,
      };
    }
  }

  // 2. Partial / half-idiom match (e.g. quoting half of a 2-part saying in E column)
  if (kZh.length >= 3) {
    let bestEntry: IdiomEntry | null = null;
    let bestVarZh = "";
    for (const id of idioms) {
      if (!id.targetText?.trim()) continue;
      for (const zv of id.zhVariants) {
        const kZv = normMatchKey(zv);
        if (kZv.length > kZh.length && kZv.includes(kZh)) {
          if (!bestEntry || kZv.length < normMatchKey(bestVarZh).length) {
            bestEntry = id;
            bestVarZh = zv;
          }
        }
      }
    }
    if (bestEntry) {
      const aiHit = (kZh ? aiCache?.get(kZh) : undefined) ?? (kEn ? aiCache?.get(kEn) : undefined);
      if (aiHit?.targetText) {
        return {
          found: true,
          text: applyLanguageSpecialCleanup(stripOuterDoubleQuotes(aiHit.targetText.trim()), rule.langCode),
          source: `俗语表半句精准截取「${bestVarZh}」`,
          isHalf: true,
        };
      }
      const cropped = cropHalfClauseToChineseAlignment(
        bestEntry.targetText.trim(),
        bestEntry.enVariants[0] ?? "",
        bestVarZh,
        item.enSpan,
        item.zhSpan,
        rule,
      );
      return {
        found: true,
        text: cropped,
        source: `俗语表半句截取「${bestVarZh}」`,
        isHalf: true,
      };
    }
  }

  return { found: false, text: "", source: "" };
}

function lookupSingleBlueItem(
  item: ScannedBlueSpanItem,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
  specialProfiles: LanguageSpecialRuleProfile[],
): { found: boolean; text: string; source: string; warning?: boolean } {
  if (!catalog) {
    return {
      found: false,
      text: `[待加载${rule.langName}资料库: ${item.zhSpan || item.enSpan}]`,
      source: "未加载云端语料库",
      warning: true,
    };
  }

  const tryIdiom = () => lookupIdiomAligned(item, catalog.idioms, rule, catalog.aiVerifiedExcerpts);

  const tryBible = () => {
    const bRes = lookupBibleInCatalog(item.zhSpan, item.enSpan, catalog, specialProfiles);
    if (!bRes.found || !bRes.targetText) return null;
    // Further align to half-verse if `item.zhSpan` is shorter than the matched verse
    const pools = [
      ...(catalog.catholicBibleEntries ?? []),
      ...catalog.bibleEntries,
      ...(catalog.onlineBibleEntries ?? []),
    ];
    const kZh = normMatchKey(item.zhSpan);
    const hostVerse = kZh
      ? pools.find((e) => normMatchKey(e.chinese).includes(kZh) && e.targetText.trim())
      : undefined;
    const aligned = hostVerse
      ? cropHalfClauseToChineseAlignment(
          bRes.targetText,
          hostVerse.english,
          hostVerse.chinese,
          item.enSpan,
          item.zhSpan,
          rule,
        )
      : stripOuterDoubleQuotes(bRes.targetText).trim();
    return {
      found: true,
      text: aligned,
      source: bRes.note,
      warning: bRes.fromOnlineBible,
    };
  };

  const tryHymn = () => {
    const hRes = lookupHymnLineInCatalog(item.zhSpan, item.enSpan, catalog, rule);
    if (hRes.found && hRes.targetText) {
      return {
        found: true,
        text: stripOuterDoubleQuotes(hRes.targetText).trim(),
        source: hRes.note,
      };
    }
    return null;
  };

  const tryGodWords = () => {
    const gRes = lookupGodWordsInCatalog(
      item.zhSpan,
      item.enSpan,
      catalog,
      rule,
      specialProfiles,
      item.citationHint,
    );
    if (gRes.found && gRes.targetText) {
      // Ensure half-clause precision when `item.zhSpan` is a single clause inside a long sentence
      let rawBody = stripOuterDoubleQuotes(gRes.targetText.trim()).trim();
      const spkPrefixes = [
        catalog.godSaysText?.trim(),
        catalog.commonFixedTerms.get("神说：")?.trim(),
        catalog.commonFixedTerms.get("主耶稣说：")?.trim(),
      ].filter((x): x is string => Boolean(x));
      if (!/^(?:全能神说|神说|主耶稣说)/.test(item.zhSpan)) {
        for (const sp of spkPrefixes) {
          if (rawBody.startsWith(sp)) {
            rawBody = stripOuterDoubleQuotes(rawBody.slice(sp.length).trim()).trim();
            break;
          }
        }
      }
      if (gRes.chineseText && normMatchKey(gRes.chineseText).length > normMatchKey(item.zhSpan).length * 1.25) {
        rawBody = cropHalfClauseToChineseAlignment(
          rawBody,
          gRes.englishText || item.enSpan,
          gRes.chineseText,
          item.enSpan,
          item.zhSpan,
          rule,
        );
      }
      return {
        found: true,
        text: rawBody,
        source: gRes.note,
      };
    }

    // Fallback for split 2-line half-clauses where `item.zhSpan` alone was too short to locate the paragraph,
    // using `item.contextZh` / `item.contextEn` to locate the host paragraph and then cropping strictly to `item.zhSpan`!
    const cleanCtxZh = stripSurroundingQuotesAndPunct(item.contextZh);
    const cleanCtxEn = stripSurroundingQuotesAndPunct(item.contextEn);
    if (cleanCtxZh.length > item.zhSpan.length + 3) {
      const allParas: ArticleParagraph[] = [
        ...[...catalog.articleDocsCache.values()].flat(),
        ...[...(catalog.fellowshipDocsCache?.values() ?? [])].flat(),
      ];
      const hit = matchBestParagraphSpan(allParas, cleanCtxZh, cleanCtxEn);
      if (hit && hit.paragraph.target.trim()) {
        const cropped = cropHalfClauseToChineseAlignment(
          hit.paragraph.target,
          hit.paragraph.english,
          hit.paragraph.chinese,
          item.enSpan,
          item.zhSpan,
          rule,
        );
        if (cropped) {
          return {
            found: true,
            text: cropped,
            source: "跨行上下文定位单篇并按本行半句精准截取",
          };
        }
      }
    }
    return null;
  };

  if (item.hintCategory === "idiom") {
    const idHit = tryIdiom();
    if (idHit.found) return { found: true, text: idHit.text, source: idHit.source };
  }
  if (item.hintCategory === "bible") {
    const bHit = tryBible();
    if (bHit) return bHit;
  }
  if (item.hintCategory === "hymn") {
    const hHit = tryHymn();
    if (hHit) return hHit;
  }
  if (item.hintCategory === "god_words") {
    const gHit = tryGodWords();
    if (gHit) return gHit;
  }

  // Auto cascade across Idiom -> Bible -> God's words -> Hymn
  const idAuto = tryIdiom();
  if (idAuto.found) return { found: true, text: idAuto.text, source: idAuto.source };

  const bAuto = tryBible();
  if (bAuto) return bAuto;

  const gAuto = tryGodWords();
  if (gAuto) return gAuto;

  const hAuto = tryHymn();
  if (hAuto) return hAuto;

  return {
    found: false,
    text: `[待查补: ${item.zhSpan || item.enSpan}]`,
    source: `未在「${rule.langName}」俗语表/单篇库/圣经库命中`,
    warning: true,
  };
}

/**
 * Combines existing English Note instructions with extracted target-language lines WITHOUT overwriting the English note.
 */
export function appendExtractedLinesToNotePreservingEnglish(
  originalNote: string,
  extractedLines: string[],
): string {
  const orig = (originalNote || "").trim();
  const cleanLines = extractedLines.map((l) => l.trim()).filter(Boolean);
  if (cleanLines.length === 0) return orig;
  if (!orig) return cleanLines.join("\n");

  const toAppend = cleanLines.filter((line) => !orig.includes(line));
  if (toAppend.length === 0) return orig;
  return `${orig}\n${toAppend.join("\n")}`;
}

export async function generateHandoffWorkbookForLanguage(opts: {
  scanned: ScannedHandoffSource;
  target: HandoffLanguageTargetInput;
  dateYmd: string;
}): Promise<HandoffGeneratedWorkbook> {
  const { scanned, target, dateYmd } = opts;
  const rule = target.rule ?? resolvePunctuationRule(target.langName);
  const langPrefix = resolveDefaultHandoffPrefix(rule.langName, target.langPrefix);
  const templateBytes =
    target.templateXlsxBytes ?? (await buildBuiltinFallbackHandoffTemplateXlsx(rule.langName));

  const evaluatedRows: HandoffEvaluatedRow[] = [];
  const updatedNotesByRowIndex = new Map<number, string>();

  for (const task of scanned.tasks) {
    if (task.kind === "proxy_template") {
      const proxyRes = resolveHandoffSpecialProxyNote(
        rule.langName,
        task.originalNote,
        target.specialProxyOverride,
      );
      updatedNotesByRowIndex.set(task.rowIndex, proxyRes.text);
      evaluatedRows.push({
        rowIndex: task.rowIndex,
        excelRowNumber: task.excelRowNumber,
        lineNumber: task.lineNumber,
        kind: "proxy_template",
        status: proxyRes.foundPreset ? "matched" : "warning",
        chineseFull: task.chineseFull,
        englishFull: task.englishFull,
        blueSpansZh: [],
        originalNote: task.originalNote,
        extractedLines: proxyRes.foundPreset ? [proxyRes.text] : [],
        noteAfter: proxyRes.text,
        sourceSummary: proxyRes.foundPreset
          ? `已套入「${rule.langName}」特殊代讲字幕模版`
          : `「${rule.langName}」暂无内置特殊代讲模版，请人工核对 H 列`,
      });
      continue;
    }

    const extractedLines: string[] = [];
    const sources: string[] = [];
    let anyMissing = false;
    let anyWarn = false;

    for (const item of task.blueItems) {
      const res = lookupSingleBlueItem(
        item,
        target.catalog,
        rule,
        target.specialProfiles ?? [],
      );
      extractedLines.push(res.text);
      sources.push(res.source);
      if (!res.found) anyMissing = true;
      if (res.warning) anyWarn = true;
    }

    const noteAfter = appendExtractedLinesToNotePreservingEnglish(task.originalNote, extractedLines);
    updatedNotesByRowIndex.set(task.rowIndex, noteAfter);

    const status: WorkflowRowStatus = anyMissing
      ? target.catalog
        ? "missing"
        : "warning"
      : anyWarn
        ? "warning"
        : "matched";

    evaluatedRows.push({
      rowIndex: task.rowIndex,
      excelRowNumber: task.excelRowNumber,
      lineNumber: task.lineNumber,
      kind: "blue_excerpt",
      status,
      chineseFull: task.chineseFull,
      englishFull: task.englishFull,
      blueSpansZh: task.blueItems.map((b) => b.zhSpan),
      originalNote: task.originalNote,
      extractedLines,
      noteAfter,
      sourceSummary: sources.join("；"),
    });
  }

  let matchedCount = 0;
  let warningCount = 0;
  let missingCount = 0;
  for (const er of evaluatedRows) {
    if (er.status === "matched") matchedCount += 1;
    else if (er.status === "warning") warningCount += 1;
    else if (er.status === "missing") missingCount += 1;
  }

  const fallbackStem = scanned.script.sourceName.replace(/\.xlsx$/i, "");
  const cloudTitle = formatHandoffOutputName(
    langPrefix,
    scanned.script.f3EnglishTitle,
    scanned.script.e3ChineseTitle || fallbackStem,
    dateYmd,
    scanned.script.h1Text,
    false,
  );
  const localFileName = `${formatHandoffOutputName(
    langPrefix,
    scanned.script.f3EnglishTitle,
    scanned.script.e3ChineseTitle || fallbackStem,
    dateYmd,
    scanned.script.h1Text,
    true,
  )}.xlsx`;

  return {
    key: `${scanned.script.id}__${rule.langCode}`,
    scriptId: scanned.script.id,
    sourceName: scanned.script.sourceName,
    langName: rule.langName,
    langCode: rule.langCode,
    langPrefix,
    cloudTitle,
    localFileName,
    h1Text: scanned.script.h1Text,
    f3EnglishTitle: scanned.script.f3EnglishTitle,
    e3ChineseTitle: scanned.script.e3ChineseTitle,
    sourceScript: scanned.script,
    ...(target.templateCloudUrl ? { templateCloudUrl: target.templateCloudUrl } : {}),
    templateXlsxBytes: templateBytes,
    evaluatedRows,
    updatedNotesByRowIndex,
    stats: {
      totalActionRows: evaluatedRows.length,
      matchedCount,
      warningCount,
      missingCount,
    },
  };
}

export async function buildMergedHandoffWorkbookBytes(wb: HandoffGeneratedWorkbook): Promise<Uint8Array> {
  return mergeHandoffIntoTemplateXlsx({
    templateXlsxBytes: wb.templateXlsxBytes,
    sourceScript: wb.sourceScript,
    updatedNotesByRowIndex: wb.updatedNotesByRowIndex,
  });
}
