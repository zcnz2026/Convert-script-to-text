import type { LanguageCatalog, RichSheetGrid } from "../catalog/catalog-types";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import { type DocxRun, classifyDocxRow } from "../docx/docx-model";
import {
  formatQuotedBlockLines,
  normalizeBlockInnerQuotes,
  stripOuterDoubleQuotes,
} from "../engine/punctuation";
import { findArticleInCatalog } from "../engine/text-matcher";
import type { PunctuationRule } from "../types/domain";
import {
  type GodWordsLookupResult,
  cellHasBlueStyle,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  isRtlLanguage,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnTitleInCatalog,
} from "./shared-helpers";
import type {
  ExtractScriptureDocInput,
  ExtractScripturePlacementMode,
  ExtractScriptureYtbInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

const PURE_HUMAN_HEADING_RE =
  /^(?:【(?:标题字幕|主播|主播\+字幕|主持人|短片旁白|说明)】|重点提要|主播导语|主播结语|祷告|主祷文|大家齐读全能神的话语|基督徒分享认识|合唱神话语诗歌)/;

type SpeakerPrefixKind = "almighty" | "god" | "jesus" | "none";

interface InlineScriptureSegment {
  kind: "quote_with_cite" | "daily_words" | "book_mention" | "bible";
  speakerKind: SpeakerPrefixKind;
  zh: string;
  en: string;
  citeZh?: string;
  citeEn?: string;
}

function detectSpeakerKind(zhPrefix: string, enPrefix: string): SpeakerPrefixKind {
  const z = (zhPrefix || "").trim();
  const e = (enPrefix || "").trim();
  // Note: "全能神的话：" / "Almighty God's words:" is human narration intro, NOT a speaker prefix ("全能神说：" / "Almighty God says:")!
  if (/^(?:全能神的话说|全能神说)[：:]?$/.test(z) || /^Almighty God says\s*[:：]?$/i.test(e)) {
    return "almighty";
  }
  if (/^主耶稣说[：:]?$/.test(z) || /^The Lord Jesus says\s*[:：]?$/i.test(e)) {
    return "jesus";
  }
  if (/^(?:神的话说|神话语说|神说)[：:]?$/.test(z) || /^God says\s*[:：]?$/i.test(e)) {
    return "god";
  }
  return "none";
}

function resolveLocalizedSpeakerPrefix(
  speakerKind: SpeakerPrefixKind,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
): string {
  if (speakerKind === "none" || !catalog) return "";
  let raw = "";
  if (speakerKind === "almighty") {
    raw = catalog.godSaysText || "Almighty God says:";
  } else if (speakerKind === "jesus") {
    raw = catalog.commonFixedTerms.get("主耶稣说：") || "The Lord Jesus says:";
  } else if (speakerKind === "god") {
    raw = catalog.commonFixedTerms.get("神说：") || catalog.godSaysText || "God says:";
  }
  raw = raw.trim();
  if (!raw) return "";
  if (rule.langCode === "ko") {
    raw = raw
      .replace(/전능하신\s*하나님이\s*말씀하셨다\.?$/, "전능하신 하나님께서 말씀하셨습니다.")
      .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\.?$/, "하나님께서 말씀하셨습니다.")
      .replace(/주\s*예수님이\s*말씀하셨다\.?$/, "주 예수님께서 말씀하셨습니다.");
  }
  return raw;
}

function extractInlineScriptureSegments(zh: string, en: string): InlineScriptureSegment[] {
  const segs: InlineScriptureSegment[] = [];
  const textZh = (zh || "").trim();
  const textEn = (en || "").trim();

  // Pre-collect English quotes with optional speaker prefix and optional trailing citation
  const enQuotes: Array<{ spkEn: string; quoteEn: string; citeEn: string }> = [];
  const enQuoteGlobalRe =
    /((?:Almighty God says|God says|The Lord Jesus says)\s*:\s*)?[“"]([^”"]+)[”"](\s*\((?:from\s+)?(?:The Word,\s*Vol\.[^)]+|[1-3]?\s*[A-Za-z][A-Za-z\s]{1,22}\d+\s*:\s*\d+[^)]*)\))?/gi;
  for (const em of textEn.matchAll(enQuoteGlobalRe)) {
    const q = (em[2] ?? "").trim();
    if (!q) continue;
    enQuotes.push({
      spkEn: (em[1] ?? "").trim(),
      quoteEn: q,
      citeEn: (em[3] ?? "").trim(),
    });
  }
  let enCursor = 0;

  // Pattern 1: 全能神说：“...”(可选摘自，含（《话...》）括号包裹) or “...”《话...》 / “...”（《话...》）
  const quoteRegex =
    /(?:((?:全能神的话说|全能神的话|全能神说|神话语说|神的话说|神的话|神说|主耶稣说)[：:])\s*“([^”]+)”\s*([（(]?\s*《话[^》]+》\s*[)）]?|[（(][^()（）\n]*\d+\s*[:：]\s*\d+[^()（）\n]*[)）])?|“([^”]{8,})”\s*([（(]?\s*《话[^》]+》\s*[)）]?))/g;
  for (const m of textZh.matchAll(quoteRegex)) {
    const spkZh = (m[1] ?? "").trim();
    const qZh = (m[2] ?? m[4] ?? "").trim();
    const rawCZh = (m[3] ?? m[5] ?? "").trim();
    const cZh = /《话[^》]+》/.exec(rawCZh)?.[0] ?? rawCZh;
    if (!qZh) continue;

    // Pair with matching English quote (preferring one that has speaker/citation or similar length)
    let matchedEn: { spkEn: string; quoteEn: string; citeEn: string } | undefined;
    for (let ei = enCursor; ei < enQuotes.length; ei += 1) {
      const cand = enQuotes[ei];
      if (cand.spkEn || cand.citeEn || enQuotes.length === 1 || cand.quoteEn.length >= Math.min(20, qZh.length)) {
        matchedEn = cand;
        enCursor = ei + 1;
        break;
      }
    }
    const spkEn = matchedEn?.spkEn ?? "";
    const qEn = matchedEn?.quoteEn ?? "";
    const cEn = matchedEn?.citeEn ?? "";
    const speakerKind = detectSpeakerKind(spkZh, spkEn);
    const isBibleCite =
      (Boolean(cZh) && !/《话/.test(cZh) && /\d+\s*[:：]\s*\d+/.test(cZh)) ||
      (Boolean(cEn) && !/The Word,\s*Vol/i.test(cEn) && /\d+\s*:\s*\d+/.test(cEn));

    segs.push({
      kind: isBibleCite ? "bible" : "quote_with_cite",
      speakerKind,
      zh: spkZh && speakerKind !== "none" ? `${spkZh}“${qZh}”` : `“${qZh}”`,
      en: qEn ? (spkEn && speakerKind !== "none" ? `${spkEn} “${qEn}”` : `“${qEn}”`) : "",
      ...(cZh ? { citeZh: cZh } : {}),
      ...(cEn ? { citeEn: cEn } : {}),
    });
  }

  // Pattern 1b: 《每日神话》：“...” / God's Daily Words: “...”
  if (segs.length === 0) {
    const dailyM = /《每日神话》[：:]\s*“([^”]+)”/.exec(textZh);
    if (dailyM?.[1]) {
      const enDailyM = /God[’']s Daily Words[：:]\s*[“"]([^”"]+)[”"]/i.exec(textEn);
      segs.push({
        kind: "daily_words",
        speakerKind: "none",
        zh: `“${dailyM[1].trim()}”`,
        en: enDailyM?.[1] ? `“${enDailyM[1].trim()}”` : "",
      });
    }
  }

  // Pattern 2: Mention of 《话在肉身显现》卷X《篇名》 without direct quote
  if (segs.length === 0) {
    const bookMentionM =
      /《话在肉身显现》[卷第一二三四五六七八九\d\s]*《([^》]+)》/.exec(textZh);
    if (bookMentionM) {
      const enTitleM = /“([^”]+)”\s+in\s+Vol\.\s*\d+\s+of\s+The Word Appears in the Flesh/i.exec(
        textEn,
      );
      segs.push({
        kind: "book_mention",
        speakerKind: "none",
        zh: bookMentionM[1].trim(),
        en: enTitleM?.[1]?.trim() ?? "",
      });
    }
  }

  return segs;
}

const EMBEDDED_SCRIPTURE_NONBOLD_RE =
  /([’'‘»”"]\s*)([（(][^()（）\n]{2,40}?\d+\s*[,:：]\s*\d+[^()（）\n]*[)）])|([?？!！.。][\s\u00A0]*)([（(][^()（）\d\n]{1,180}[)）])/gu;

function pushStyledExtractBodyRuns(
  runs: DocxRun[],
  bodyText: string,
  bodySz: number,
  citeSz: number,
  font: string,
  noSpaceAfterParen = false,
): void {
  if (!bodyText) return;
  let pos = 0;
  for (const m of bodyText.matchAll(EMBEDDED_SCRIPTURE_NONBOLD_RE)) {
    const matchIdx = m.index ?? 0;
    if (m[2] !== undefined) {
      const cStart = matchIdx + m[1].length;
      const cEnd = cStart + m[2].length;
      if (cStart > pos) {
        runs.push({ text: bodyText.slice(pos, cStart), color: "0000FF", bold: true, szHalfPt: bodySz, font });
      }
      runs.push({ text: m[2], color: "0000FF", bold: false, szHalfPt: citeSz, font });
      pos = cEnd;
    } else if (m[4] !== undefined) {
      const pStart = matchIdx + m[3].length;
      const pEnd = pStart + m[4].length;
      if (pStart > pos) {
        runs.push({ text: bodyText.slice(pos, pStart), color: "0000FF", bold: true, szHalfPt: bodySz, font });
      }
      const afterParen = !noSpaceAfterParen && bodyText[pEnd] && !/\s/.test(bodyText[pEnd]) ? `${m[4]} ` : m[4];
      runs.push({ text: afterParen, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      pos = pEnd;
    }
  }
  if (pos < bodyText.length) {
    runs.push({ text: bodyText.slice(pos), color: "0000FF", bold: true, szHalfPt: bodySz, font });
  }
}

/**
 * Formats an extracted complete-sentence God's words block into canonical blue + bold `DocxRun[]`
 * matching the English reference layout (4.1 & 4.2):
 * - Optional blue non-bold speaker prefix (`全能神说：` / `神说：` / `主耶稣说：` localized)
 * - Blue non-bold outer opening quote
 * - Blue bold God's words body (inner double quotes converted to single quotes; trailing period stripped before inline citation while `?` / `!` is preserved)
 * - Blue non-bold outer closing quote + optional inline bracketed citation + trailing sentence period
 */
function formatExtractedGodWordsRuns(opts: {
  rawTargetText: string;
  speakerKind: SpeakerPrefixKind;
  hasOuterQuotes: boolean;
  inlineCiteRaw?: string;
  catalog: LanguageCatalog;
  rule: PunctuationRule;
}): { text: string; runs: DocxRun[]; citeResolved: boolean } {
  const { rawTargetText, speakerKind, hasOuterQuotes, inlineCiteRaw, catalog, rule } = opts;
  const typo = getLanguageTypographySpec(rule.langCode);
  const bodySz = typo.bodyHalfPt;
  const citeSz = typo.citationHalfPt;
  const font = typo.fontFamily;
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);
  const noSpaceAfterColon = /^(?:zh|ja|km|my)/i.test(rule.langCode);
  const noSpaceBeforeCite = /^(?:zh|ja|km|my|ko)/i.test(rule.langCode);

  const spkPrefix = resolveLocalizedSpeakerPrefix(speakerKind, catalog, rule);
  const allKnownPrefixes = [
    spkPrefix,
    catalog.godSaysText?.trim(),
    catalog.commonFixedTerms.get("神说：")?.trim(),
    catalog.commonFixedTerms.get("主耶稣说：")?.trim(),
  ].filter((x): x is string => Boolean(x));

  let cleanBody = (rawTargetText || "").replace(/\[[a-z]\]/g, "").trim();
  for (const kp of allKnownPrefixes) {
    if (cleanBody.startsWith(kp)) {
      cleanBody = cleanBody.slice(kp.length).trim();
      break;
    }
  }
  cleanBody = stripOuterDoubleQuotes(cleanBody).trim();
  cleanBody = normalizeBlockInnerQuotes([cleanBody], rule)[0] ?? cleanBody;
  cleanBody = applyLanguageSpecialCleanup(cleanBody, rule.langCode, { isGodWords: true }).trim();

  let inlineCite = "";
  let citeResolved = true;
  if (inlineCiteRaw) {
    const fmtCite = formatArticleCitation(inlineCiteRaw, "citation", catalog, rule, false).replace(/\.\s*$/, "").trim();
    const valid = Boolean(
      fmtCite && !fmtCite.includes("[待") && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(fmtCite)),
    );
    if (valid) {
      inlineCite = fmtCite;
    } else {
      citeResolved = false;
    }
  }

  const pChar = rule.sentencePeriodChar ?? ".";
  const endsQuestionOrBang = /[!?！？…]$/u.test(cleanBody);
  const periodOutside =
    rule.periodMode === "outside" ||
    rule.periodQuotePattern === `${rule.doubleClose.trim()}.` ||
    rule.periodQuotePattern === `${rule.doubleClose.trim()}${pChar}`;

  const runs: DocxRun[] = [];
  if (spkPrefix) {
    runs.push({
      text: noSpaceAfterColon ? spkPrefix : `${spkPrefix} `,
      color: "0000FF",
      bold: false,
      szHalfPt: bodySz,
      font,
    });
  }

  if (!hasOuterQuotes && !inlineCite) {
    if (!endsQuestionOrBang && pChar && !cleanBody.endsWith(pChar)) {
      cleanBody = `${cleanBody}${pChar}`;
    }
    pushStyledExtractBodyRuns(runs, cleanBody, bodySz, citeSz, font, noSpaceAfterColon);
  } else {
    const hasInlineCite = Boolean(inlineCite);
    const openQ =
      (!hasInlineCite && rule.noCitationDoubleOpen ? rule.noCitationDoubleOpen : rule.doubleOpen) || "“";
    const closeQ =
      (!hasInlineCite && rule.noCitationDoubleClose ? rule.noCitationDoubleClose : rule.doubleClose) || "”";

    let bodyFinal = cleanBody;
    let closingText = closeQ;
    let trailingAfterCite = "";

    if (hasInlineCite) {
      if (rule.periodInsideQuoteNotAfterCitation) {
        if (!endsQuestionOrBang && pChar && !bodyFinal.endsWith(pChar)) {
          bodyFinal = `${bodyFinal}${pChar}`;
        }
      } else {
        if (!endsQuestionOrBang && pChar) {
          bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
          trailingAfterCite = pChar;
        }
      }
      closingText = noSpaceBeforeCite ? closeQ : `${closeQ} `;
    } else if (!endsQuestionOrBang && pChar) {
      if (periodOutside) {
        bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
        closingText = `${closeQ}${pChar}`;
      } else if (!bodyFinal.endsWith(pChar)) {
        bodyFinal = `${bodyFinal}${pChar}`;
      }
    }

    runs.push({ text: openQ, color: "0000FF", bold: false, szHalfPt: bodySz, font });
    pushStyledExtractBodyRuns(runs, bodyFinal, bodySz, citeSz, font, noSpaceAfterColon);
    runs.push({ text: closingText, color: "0000FF", bold: false, szHalfPt: bodySz, font });
    if (inlineCite) {
      runs.push({ text: inlineCite, color: "0000FF", bold: false, szHalfPt: citeSz, font });
      if (trailingAfterCite) {
        runs.push({ text: trailingAfterCite, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      }
    }
  }

  const text = runs.map((r) => r.text).join("").trim();
  return { text, runs, citeResolved };
}

/**
 * Builds mandatory truncation / no-truncation Word comment (`text` + rich `runs` with red strikethrough
 * `{ color: "FF0000", strike: true }` on cropped prefix/suffix, matching Page 7 `Yi Xin` review comment convention).
 */
function buildExtractTruncationComment(
  g: GodWordsLookupResult,
  rule: PunctuationRule,
  baseCommentsText = "",
): { isTruncated: boolean; text: string; runs: DocxRun[] } {
  const typo = getLanguageTypographySpec(rule.langCode);
  const font = typo.fontFamily;
  const td = g.truncationDetail;
  const baseMentionsCrop = /截取|删节|省略/.test(baseCommentsText);
  const isTruncated = Boolean(
    g.isTruncatedOrModified ||
      td?.hasHeadCrop ||
      td?.hasTailCrop ||
      td?.hasMidEllipsis ||
      baseMentionsCrop,
  );

  if (!isTruncated) {
    return {
      isTruncated: false,
      text: "无需截取（完整原句）",
      runs: [{ text: "【无需截取】完整原句", color: "166534", bold: true, szHalfPt: 20, font: "宋体" }],
    };
  }

  const runs: DocxRun[] = [];
  const plainParts: string[] = [];

  const headerLabel = td?.hasMidEllipsis
    ? "【需截取】中英底稿含句中省略号或首尾截取，已摘完整原句（红字删除线为已截去部分，请核对）："
    : "【需截取】中英底稿有截取，已摘完整原句（红字删除线为已截去部分，请人工截取）：";
  runs.push({ text: headerLabel, color: "B91C1C", bold: true, szHalfPt: 20, font: "宋体" });
  plainParts.push(headerLabel);

  if (td && (td.deletedTargetPrefix || td.deletedTargetSuffix)) {
    runs.push({ text: "\n", szHalfPt: 20, font });
    if (td.deletedTargetPrefix) {
      runs.push({ text: td.deletedTargetPrefix, color: "FF0000", strike: true, szHalfPt: 20, font });
    }
    runs.push({ text: td.croppedTarget, szHalfPt: 20, font });
    if (td.deletedTargetSuffix) {
      runs.push({ text: td.deletedTargetSuffix, color: "FF0000", strike: true, szHalfPt: 20, font });
    }
    plainParts.push(
      `${td.deletedTargetPrefix ? `[截去开头: ${td.deletedTargetPrefix}]` : ""}${td.croppedTarget}${td.deletedTargetSuffix ? `[截去结尾: ${td.deletedTargetSuffix}]` : ""}`,
    );
  }

  if (td && (td.deletedEnPrefix || td.deletedEnSuffix)) {
    const preLen = td.deletedEnPrefix.length;
    const sufLen = td.deletedEnSuffix.length;
    const fullEn = td.fullSentenceEn || "";
    const keptEn =
      fullEn.length >= preLen + sufLen
        ? fullEn.slice(preLen, fullEn.length - sufLen)
        : fullEn;
    runs.push({ text: "\n英文截取对照：", bold: true, szHalfPt: 20, font: "宋体" });
    if (td.deletedEnPrefix) {
      runs.push({ text: td.deletedEnPrefix, color: "FF0000", strike: true, szHalfPt: 20, font: "Times New Roman" });
    }
    if (keptEn) {
      runs.push({ text: keptEn, szHalfPt: 20, font: "Times New Roman" });
    }
    if (td.deletedEnSuffix) {
      runs.push({ text: td.deletedEnSuffix, color: "FF0000", strike: true, szHalfPt: 20, font: "Times New Roman" });
    }
    plainParts.push(
      `英文对照：${td.deletedEnPrefix ? `[-${td.deletedEnPrefix}-]` : ""}${keptEn}${td.deletedEnSuffix ? `[-${td.deletedEnSuffix}-]` : ""}`,
    );
  } else if (td && (td.deletedZhPrefix || td.deletedZhSuffix)) {
    runs.push({
      text: `\n中文已截去：${[td.deletedZhPrefix ? `开头「${td.deletedZhPrefix}」` : "", td.deletedZhSuffix ? `结尾「${td.deletedZhSuffix}」` : ""].filter(Boolean).join("、")}`,
      color: "FF0000",
      strike: true,
      szHalfPt: 20,
      font: "宋体",
    });
    plainParts.push(`中文已截去：${td.deletedZhPrefix}${td.deletedZhSuffix}`);
  }

  if (baseCommentsText) {
    runs.push({ text: `\n底稿批注：${baseCommentsText}`, szHalfPt: 20, font: "宋体" });
    plainParts.push(`底稿批注：${baseCommentsText}`);
  }

  return {
    isTruncated: true,
    text: plainParts.join("\n"),
    runs,
  };
}

function applyPlacementToRowPreview(opts: {
  basePreview: Omit<WorkflowRowPreview, "targetAfter" | "targetRuns" | "comment" | "commentRuns" | "commentColIndex">;
  placementMode: ExtractScripturePlacementMode;
  existingTarget: string;
  extractedText: string;
  extractedRuns?: DocxRun[];
  reviewCommentText?: string;
  reviewCommentRuns?: DocxRun[];
}): WorkflowRowPreview {
  const {
    basePreview,
    placementMode,
    existingTarget,
    extractedText,
    extractedRuns,
    reviewCommentText,
    reviewCommentRuns,
  } = opts;

  if (placementMode === "comment_only") {
    const combinedRuns: DocxRun[] = [];
    if (extractedRuns && extractedRuns.length > 0) {
      combinedRuns.push(...extractedRuns);
    } else if (extractedText) {
      combinedRuns.push({ text: extractedText, color: "0000FF", szHalfPt: 24 });
    }
    if (reviewCommentRuns && reviewCommentRuns.length > 0) {
      if (combinedRuns.length > 0) combinedRuns.push({ text: "\n", szHalfPt: 20, font: "宋体" });
      combinedRuns.push(...reviewCommentRuns);
    } else if (reviewCommentText) {
      if (combinedRuns.length > 0) combinedRuns.push({ text: "\n", szHalfPt: 20, font: "宋体" });
      combinedRuns.push({ text: reviewCommentText, szHalfPt: 20, font: "宋体" });
    }
    const combinedText = [extractedText, reviewCommentText].filter(Boolean).join("\n");
    return {
      ...basePreview,
      targetAfter: existingTarget,
      ...(combinedText ? { comment: combinedText } : {}),
      ...(combinedRuns.length > 0 ? { commentRuns: combinedRuns } : {}),
      commentColIndex: existingTarget.trim() ? 2 : 1,
    };
  }

  return {
    ...basePreview,
    targetAfter: extractedText,
    ...(extractedRuns && extractedRuns.length > 0 ? { targetRuns: extractedRuns } : {}),
    ...(reviewCommentText ? { comment: reviewCommentText } : {}),
    ...(reviewCommentRuns && reviewCommentRuns.length > 0 ? { commentRuns: reviewCommentRuns } : {}),
    commentColIndex: 2,
  };
}

export function runExtractScriptureDoc(input: ExtractScriptureDocInput): WorkflowRunResult {
  const {
    langName,
    rule,
    baseDocx,
    catalog,
    specialProfiles = [],
    placementMode = "column3",
  } = input;
  const typo = getLanguageTypographySpec(rule.langCode);
  const previewRows: WorkflowRowPreview[] = [];

  const commentById = new Map<number, string>();
  for (const c of baseDocx.comments) {
    if (c.text.trim()) commentById.set(c.id, c.text.trim());
  }

  for (let i = 0; i < baseDocx.rows.length; i += 1) {
    const row = baseDocx.rows[i];
    const zh = row.cells[0]?.text ?? "";
    const en = row.cells[1]?.text ?? "";
    const existingTarget = row.cells[2]?.text ?? "";
    const semantic = classifyDocxRow(row);
    const isBlue = cellHasBlueStyle(baseDocx, i, 0);
    const baseRowComments = [
      ...new Set(
        row.cells
          .flatMap((c) => c.commentIds ?? [])
          .filter((cid): cid is number => typeof cid === "number"),
      ),
    ]
      .map((cid) => commentById.get(cid) ?? "")
      .filter(Boolean)
      .join("；");

    // Explicitly skip all pure human headings / narration / titles / prayers
    // (unless it's a mixed_god_words paragraph containing embedded scripture/book citation)
    if (
      !zh.trim() ||
      semantic === "title" ||
      semantic === "author" ||
      semantic === "speaker_heading" ||
      (semantic !== "mixed_god_words" && PURE_HUMAN_HEADING_RE.test(zh.trim()))
    ) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: "",
        note: "标题/主播/人话段落，已跳过留空交由 GS 翻译",
      });
      continue;
    }

    if (semantic === "ellipsis") {
      previewRows.push(
        applyPlacementToRowPreview({
          basePreview: {
            rowIndex: i,
            semantic,
            status: "matched",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            note: "省略号行",
          },
          placementMode,
          existingTarget,
          extractedText: "............",
          extractedRuns: [{ text: "............", color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily }],
        }),
      );
      continue;
    }

    if (semantic === "citation") {
      const prevSem = i > 0 ? classifyDocxRow(baseDocx.rows[i - 1]) : "dialogue";
      const isDash =
        prevSem === "god_words" ||
        prevSem === "hymn_lyrics" ||
        prevSem === "ellipsis" ||
        /^(?:——|—|–|─|-)/.test(zh.trim());
      const citeOut = formatArticleCitation(zh || en, prevSem, catalog, rule, isDash);
      const hitCatalog = catalog ? Boolean(findArticleInCatalog(catalog.articles, zh || en, zh, en)) : false;
      if (hitCatalog) {
        const citeRuns: DocxRun[] = [
          { text: citeOut, color: "0000FF", bold: false, szHalfPt: typo.citationHalfPt, font: typo.fontFamily },
        ];
        previewRows.push(
          applyPlacementToRowPreview({
            basePreview: {
              rowIndex: i,
              semantic,
              status: "matched",
              chinese: zh,
              english: en,
              targetBefore: existingTarget,
              note: "已从摘自表提取对应外文摘自",
            },
            placementMode,
            existingTarget,
            extractedText: citeOut,
            extractedRuns: citeRuns,
          }),
        );
      } else {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: catalog ? "warning" : "missing",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: existingTarget,
          note: catalog ? "摘自表未命中该篇目" : "需加载语种摘自汇总表提取外文摘自",
          comment: "请从语种总表核对摘自译文",
          commentColIndex: placementMode === "comment_only" ? 1 : 2,
        });
      }
      continue;
    }

    if (semantic === "bible") {
      const b = catalog ? lookupBibleInCatalog(zh, en, catalog, specialProfiles) : null;
      if (b?.found && b.targetText) {
        const outBible = applyLanguageSpecialCleanup(b.targetText, rule.langCode, { isBible: true });
        const bibleRuns: DocxRun[] = [
          { text: outBible, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
        ];
        const specialComments = collectLanguageSpecialComments(`${outBible} ${zh} ${en}`, rule.langCode, {
          isBible: true,
          fromOnlineBible: b.fromOnlineBible,
          bibleSource: b.bibleSource,
          customProfiles: specialProfiles,
        });
        const allComments = [b.comment, ...specialComments].filter(Boolean).join("；") || "无需截取（完整经文）";
        previewRows.push(
          applyPlacementToRowPreview({
            basePreview: {
              rowIndex: i,
              semantic,
              status: b.fromOnlineBible ? "warning" : "matched",
              chinese: zh,
              english: en,
              targetBefore: existingTarget,
              note: b.note,
            },
            placementMode,
            existingTarget,
            extractedText: outBible,
            extractedRuns: bibleRuns,
            reviewCommentText: allComments,
          }),
        );
      } else {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "missing",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: existingTarget,
          note: "需从圣经库查找外文经文",
          comment: "待从本语种圣经库提取对应章节经文",
          commentColIndex: placementMode === "comment_only" ? 1 : 2,
        });
      }
      continue;
    }

    if (semantic === "hymn_title") {
      if (catalog) {
        const ht = lookupHymnTitleInCatalog(zh, en, catalog, rule);
        if (ht.found && ht.targetText) {
          const hasTitleBracketsOrQuotes =
            /《[^》]+》|[“"«„]/.test(zh.trim()) || /[“"«„]/.test(en.trim());
          const cleanTitle = stripOuterDoubleQuotes(ht.targetText).trim();
          const formattedTitle =
            hasTitleBracketsOrQuotes && rule.doubleOpen && rule.doubleClose
              ? `${rule.doubleOpen}${cleanTitle}${rule.doubleClose}`
              : cleanTitle;
          const htRuns: DocxRun[] = [
            {
              text: formattedTitle,
              color: "0000FF",
              bold: true,
              szHalfPt: typo.bodyHalfPt,
              font: typo.fontFamily,
            },
          ];
          previewRows.push(
            applyPlacementToRowPreview({
              basePreview: {
                rowIndex: i,
                semantic,
                status: "matched",
                chinese: zh,
                english: en,
                targetBefore: existingTarget,
                note: ht.note,
              },
              placementMode,
              existingTarget,
              extractedText: formattedTitle,
              extractedRuns: htRuns,
              reviewCommentText: "无需截取（诗歌标题）",
            }),
          );
          continue;
        }
      }
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note: "诗歌目录未命中该歌名，留空交译者核对",
        commentColIndex: placementMode === "comment_only" ? 1 : 2,
      });
      continue;
    }

    if (semantic === "hymn_lyrics" || (semantic === "god_words" && isBlue && !zh.startsWith("“") && !/(?:全能神说|神说|主耶稣说)/.test(zh))) {
      // Universal hymn rule across ALL languages:
      // - 经历诗歌 (experience hymns, e.g. 《跟随羔羊唱新歌》) lyrics are NEVER extracted from hymn books and NEVER fallback to English!
      // - 神话诗歌 (God's words hymns) lyrics are ALWAYS extracted from single-article God's words manuscripts (`articleDocsCache`).
      let blockCiteText = "";
      for (let k = i + 1; k < Math.min(baseDocx.rows.length, i + 15); k += 1) {
        const kRow = baseDocx.rows[k];
        const kSem = classifyDocxRow(kRow);
        if (kSem === "citation") {
          blockCiteText = `${kRow.cells[0]?.text ?? ""} ${kRow.cells[1]?.text ?? ""}`.trim();
          break;
        }
        if (kSem !== "hymn_lyrics" && kSem !== "ellipsis") break;
      }
      const isExplicitExperienceHymn =
        semantic === "hymn_lyrics" &&
        Boolean(blockCiteText) &&
        /跟随羔羊唱新歌|Follow\s+the\s+Lamb/i.test(blockCiteText) &&
        !/《话[・·]|The\s+Word,\s*Vol\./i.test(blockCiteText);

      if (isExplicitExperienceHymn) {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "skipped",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: existingTarget,
          note: "经历诗歌歌词按规范不摘取（留空交译者翻译，不粘贴旧诗歌本或英文）",
        });
        continue;
      }

      if (catalog) {
        const nextRow = i + 1 < baseDocx.rows.length ? baseDocx.rows[i + 1] : undefined;
        const hasNextCite = Boolean(nextRow && classifyDocxRow(nextRow) === "citation");
        const nextCiteHint =
          (hasNextCite
            ? `${nextRow?.cells[0]?.text ?? ""} ${nextRow?.cells[1]?.text ?? ""}`.trim()
            : blockCiteText) || undefined;
        const g = lookupGodWordsInCatalog(zh, en, catalog, rule, specialProfiles, nextCiteHint, {
          fullSentenceOnly: true,
        });
        if (g.found && g.targetText) {
          const sourceHasQuotes = /^[“"«„「『]/.test(zh.trim()) || /^[“"«„"']/.test(en.trim());
          const fmt = formatExtractedGodWordsRuns({
            rawTargetText: g.targetText,
            speakerKind: "none",
            hasOuterQuotes: sourceHasQuotes && !(rule.langCode === "ko" && hasNextCite),
            catalog,
            rule,
          });
          const truncComment = buildExtractTruncationComment(g, rule, baseRowComments);
          previewRows.push(
            applyPlacementToRowPreview({
              basePreview: {
                rowIndex: i,
                semantic,
                status: truncComment.isTruncated ? "warning" : "matched",
                chinese: zh,
                english: en,
                targetBefore: existingTarget,
                note: g.note,
              },
              placementMode,
              existingTarget,
              extractedText: fmt.text,
              extractedRuns: fmt.runs,
              reviewCommentText: truncComment.text,
              reviewCommentRuns: truncComment.runs,
            }),
          );
        } else if (semantic === "hymn_lyrics" && !/《话[・·]|The\s+Word,\s*Vol\./i.test(blockCiteText)) {
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "skipped",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: "经历诗歌歌词按规范不摘取（神话诗歌统一从单篇神话库摘取）",
          });
        } else {
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: "单篇库未命中（可能该语种尚未翻译，留空交 GS）",
            ...(g.comment ? { comment: g.comment } : {}),
            commentColIndex: placementMode === "comment_only" ? 1 : 2,
          });
        }
        continue;
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status: semantic === "hymn_lyrics" ? "skipped" : "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note:
          semantic === "hymn_lyrics"
            ? "经历诗歌歌词按规范不摘取；若为神话诗歌需加载单篇神话库提取"
            : "已识别为待摘神话正文（需加载单篇库填充）",
        ...(semantic === "hymn_lyrics" ? {} : { comment: "待加载云端单篇库提取此段外文" }),
        commentColIndex: placementMode === "comment_only" ? 1 : 2,
      });
      continue;
    }

    // Check for pure God's words or mixed paragraph containing embedded God's words / book titles
    if (
      semantic === "god_words" ||
      semantic === "mixed_god_words" ||
      /(?:全能神说|全能神的话|神说|主耶稣说|《话在肉身显现》|《每日神话》|《话・)/.test(zh)
    ) {
      const inlineSegs = extractInlineScriptureSegments(zh, en);

      if (
        semantic === "god_words" &&
        (zh.trim().startsWith("“") || /^(?:全能神说|神说|主耶稣说)[：:]/.test(zh.trim()))
      ) {
        if (catalog) {
          const nextRow = i + 1 < baseDocx.rows.length ? baseDocx.rows[i + 1] : undefined;
          const hasNextCite = Boolean(nextRow && classifyDocxRow(nextRow) === "citation");
          const inlineCiteOnSameRow =
            /[（(]?\s*(《话[^》]+》)\s*[)）]?\s*[。.]?\s*$/.exec(zh.trim())?.[1] ||
            /(\((?:from\s+)?The Word,\s*Vol\.[^)]+\))\s*[.]?\s*$/i.exec(en.trim())?.[1];
          const nextCiteHint =
            inlineCiteOnSameRow ||
            (hasNextCite
              ? `${nextRow?.cells[0]?.text ?? ""} ${nextRow?.cells[1]?.text ?? ""}`.trim() || undefined
              : undefined);
          const zhSpkM = /^((?:全能神说|神说|主耶稣说)[：:])/.exec(zh.trim());
          const enSpkM = /^((?:Almighty God says|God says|The Lord Jesus says)\s*:)/i.exec(en.trim());
          const speakerKind = detectSpeakerKind(zhSpkM?.[1] ?? "", enSpkM?.[1] ?? "");
          const zhNoSpk = zh
            .trim()
            .replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, "")
            .replace(/[（(]?\s*《话[^》]+》\s*[)）]?\s*[。.]?\s*$/, "")
            .trim();
          const enNoSpk = en
            .trim()
            .replace(/^(?:Almighty God says|God says|The Lord Jesus says)\s*:\s*/i, "")
            .replace(/\((?:from\s+)?The Word,\s*Vol\.[^)]+\)\s*[.]?\s*$/i, "")
            .trim();
          const sourceHasQuotes =
            /^[“"«„「『]/.test(zhNoSpk) ||
            /^[“"«„"']/.test(enNoSpk) ||
            speakerKind !== "none" ||
            Boolean(inlineCiteOnSameRow);

          const g = lookupGodWordsInCatalog(zhNoSpk, enNoSpk, catalog, rule, specialProfiles, nextCiteHint, {
            fullSentenceOnly: true,
          });
          if (g.found && g.targetText) {
            const fmt = formatExtractedGodWordsRuns({
              rawTargetText: g.targetText,
              speakerKind,
              hasOuterQuotes: sourceHasQuotes && !(rule.langCode === "ko" && hasNextCite && !inlineCiteOnSameRow),
              inlineCiteRaw: inlineCiteOnSameRow,
              catalog,
              rule,
            });
            const truncComment = buildExtractTruncationComment(g, rule, baseRowComments);
            previewRows.push(
              applyPlacementToRowPreview({
                basePreview: {
                  rowIndex: i,
                  semantic,
                  status: truncComment.isTruncated || !fmt.citeResolved ? "warning" : "matched",
                  chinese: zh,
                  english: en,
                  targetBefore: existingTarget,
                  note: `${g.note}（完整原句）`,
                },
                placementMode,
                existingTarget,
                extractedText: fmt.text,
                extractedRuns: fmt.runs,
                reviewCommentText: truncComment.text,
                reviewCommentRuns: truncComment.runs,
              }),
            );
          } else {
            previewRows.push({
              rowIndex: i,
              semantic,
              status: "missing",
              chinese: zh,
              english: en,
              targetBefore: existingTarget,
              targetAfter: existingTarget,
              note: g.note,
              ...(g.comment ? { comment: g.comment } : {}),
              commentColIndex: placementMode === "comment_only" ? 1 : 2,
            });
          }
        } else {
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: "已识别为待摘神话引语（需加载单篇库填充）",
          });
        }
        continue;
      }

      if (inlineSegs.length > 0) {
        if (catalog) {
          const extractedTexts: string[] = [];
          const extractedRuns: DocxRun[] = [];
          const commentTexts: string[] = [];
          const commentRunsAll: DocxRun[] = [];
          let missingAny = false;
          let hasAnyTruncation = false;

          for (let si = 0; si < inlineSegs.length; si += 1) {
            const seg = inlineSegs[si];
            if (extractedRuns.length > 0) {
              extractedRuns.push({ text: "\n", szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
            }
            if (seg.kind === "book_mention") {
              const cat = findArticleInCatalog(catalog.articles, seg.zh, seg.zh, seg.en);
              if (cat?.targetTitle) {
                const titled = `${rule.doubleOpen}${cat.targetTitle}${rule.doubleClose}`;
                extractedTexts.push(titled);
                extractedRuns.push({
                  text: titled,
                  color: "0000FF",
                  bold: true,
                  szHalfPt: typo.bodyHalfPt,
                  font: typo.fontFamily,
                });
                commentTexts.push("无需截取（篇名引用）");
                commentRunsAll.push({ text: "【无需截取】篇名引用", color: "166534", bold: true, szHalfPt: 20, font: "宋体" });
              } else {
                missingAny = true;
              }
            } else if (seg.kind === "daily_words") {
              const g = lookupGodWordsInCatalog(seg.zh, seg.en, catalog, rule, specialProfiles, undefined, {
                fullSentenceOnly: true,
              });
              const dailyHeader =
                catalog.commonFixedTerms.get("每日神话") ||
                catalog.commonFixedTerms.get("《每日神话》") ||
                "";
              if (g.found && g.targetText) {
                const fmt = formatExtractedGodWordsRuns({
                  rawTargetText: g.targetText,
                  speakerKind: "none",
                  hasOuterQuotes: true,
                  catalog,
                  rule,
                });
                const fullTxt = dailyHeader ? `${dailyHeader}\n${fmt.text}` : fmt.text;
                extractedTexts.push(fullTxt);
                if (dailyHeader) {
                  extractedRuns.push({
                    text: `${dailyHeader}\n`,
                    color: "0000FF",
                    bold: false,
                    szHalfPt: typo.bodyHalfPt,
                    font: typo.fontFamily,
                  });
                }
                extractedRuns.push(...fmt.runs);
                const tc = buildExtractTruncationComment(g, rule, baseRowComments);
                if (tc.isTruncated) hasAnyTruncation = true;
                if (commentRunsAll.length > 0) commentRunsAll.push({ text: "\n", szHalfPt: 20, font: "宋体" });
                commentTexts.push(tc.text);
                commentRunsAll.push(...tc.runs);
              } else {
                missingAny = true;
              }
            } else if (seg.kind === "bible") {
              const b = lookupBibleInCatalog(
                `${seg.zh} ${seg.citeZh || ""}`,
                `${seg.en} ${seg.citeEn || ""}`,
                catalog,
                specialProfiles,
              );
              if (b.found && b.targetText) {
                const spk = resolveLocalizedSpeakerPrefix(seg.speakerKind, catalog, rule);
                const bodyB = stripOuterDoubleQuotes(
                  applyLanguageSpecialCleanup(b.targetText, rule.langCode, { isBible: true }),
                ).trim();
                const citeB = b.targetCitationRef || seg.citeEn || seg.citeZh || "";
                const pChar = rule.sentencePeriodChar ?? ".";
                const endsQB = /[!?！？…]$/u.test(bodyB);
                const bodyTrim = !endsQB && citeB && pChar ? bodyB.replace(new RegExp(`\\${pChar}\\s*$`), "") : bodyB;
                if (spk) {
                  extractedRuns.push({ text: `${spk} `, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
                }
                extractedRuns.push({ text: rule.doubleOpen, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
                extractedRuns.push({ text: bodyTrim, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
                extractedRuns.push({
                  text: citeB ? `${rule.doubleClose} ` : rule.doubleClose,
                  color: "0000FF",
                  bold: false,
                  szHalfPt: typo.bodyHalfPt,
                  font: typo.fontFamily,
                });
                if (citeB) {
                  extractedRuns.push({ text: citeB, color: "0000FF", bold: false, szHalfPt: typo.citationHalfPt, font: typo.fontFamily });
                  if (!endsQB && pChar) {
                    extractedRuns.push({ text: pChar, color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily });
                  }
                }
                extractedTexts.push(extractedRuns.map((r) => r.text).join("").trim());
                commentTexts.push(b.comment || "无需截取（完整经文）");
                if (commentRunsAll.length > 0) commentRunsAll.push({ text: "\n", szHalfPt: 20, font: "宋体" });
                commentRunsAll.push({ text: b.comment || "【无需截取】完整经文", color: "166534", bold: true, szHalfPt: 20, font: "宋体" });
              } else {
                missingAny = true;
              }
            } else {
              const citeHint = seg.citeZh || seg.citeEn || undefined;
              const g = lookupGodWordsInCatalog(seg.zh, seg.en, catalog, rule, specialProfiles, citeHint, {
                fullSentenceOnly: true,
              });
              if (g.found && g.targetText) {
                const fmt = formatExtractedGodWordsRuns({
                  rawTargetText: g.targetText,
                  speakerKind: seg.speakerKind,
                  hasOuterQuotes: true,
                  inlineCiteRaw: citeHint,
                  catalog,
                  rule,
                });
                if (!fmt.citeResolved) missingAny = true;
                extractedTexts.push(fmt.text);
                extractedRuns.push(...fmt.runs);
                const tc = buildExtractTruncationComment(g, rule, baseRowComments);
                if (tc.isTruncated) hasAnyTruncation = true;
                if (commentRunsAll.length > 0) commentRunsAll.push({ text: "\n", szHalfPt: 20, font: "宋体" });
                commentTexts.push(tc.text);
                commentRunsAll.push(...tc.runs);
              } else {
                missingAny = true;
              }
            }
          }

          if (missingAny) {
            const missMsg = "部分句中神话/摘自未在单篇库命中，请人工核对";
            commentTexts.push(missMsg);
            if (commentRunsAll.length > 0) commentRunsAll.push({ text: "\n", szHalfPt: 20, font: "宋体" });
            commentRunsAll.push({ text: missMsg, color: "B91C1C", bold: true, szHalfPt: 20, font: "宋体" });
          }

          if (extractedTexts.length > 0) {
            previewRows.push(
              applyPlacementToRowPreview({
                basePreview: {
                  rowIndex: i,
                  semantic: "mixed_god_words",
                  status: missingAny || hasAnyTruncation ? "warning" : "matched",
                  chinese: zh,
                  english: en,
                  targetBefore: existingTarget,
                  note: `已跳过人话，提取句中 ${inlineSegs.length} 处完整神话/篇目及摘自`,
                },
                placementMode,
                existingTarget,
                extractedText: extractedTexts.join("\n"),
                extractedRuns,
                reviewCommentText: commentTexts.join("\n"),
                reviewCommentRuns: commentRunsAll,
              }),
            );
          } else {
            previewRows.push({
              rowIndex: i,
              semantic: "mixed_god_words",
              status: "missing",
              chinese: zh,
              english: en,
              targetBefore: existingTarget,
              targetAfter: existingTarget,
              note: "句中神话引用未在单篇库命中，请核对单篇链接",
              comment: "句中神话引用未在单篇库命中，请人工核对",
              commentColIndex: placementMode === "comment_only" ? 1 : 2,
            });
          }
        } else {
          previewRows.push({
            rowIndex: i,
            semantic: "mixed_god_words",
            status: "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: `已检出人话中嵌套 ${inlineSegs.length} 处神话/篇目引用（加载单篇库后将只摘取该部分）`,
          });
        }
        continue;
      }
    }

    // Pure human narration / testimony dialogue -> SKIP!
    previewRows.push({
      rowIndex: i,
      semantic: "dialogue",
      status: "skipped",
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: "",
      note: "纯人话段落，不摘取（留空交由 GS 翻译）",
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "extract-scripture",
      title: baseDocx.topParagraphs[0] || "交通/报道摘神话结果",
      langName,
      modeLabel: catalog
        ? placementMode === "comment_only"
          ? "摘神话/圣经 · 插入批注模式（完整原句）"
          : "摘神话/圣经 · 第三列输出模式（完整原句）"
        : "摘神话/圣经 · 交通或报道 Word（仅识别槽位）",
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: baseDocx,
      isRtl: isRtlLanguage(rule),
      placementMode,
      ...(placementMode === "comment_only" && baseDocx.tableColumnCount === 2 ? { keepTwoColumns: true } : {}),
    },
    rule,
  );
}

function extractChineseCitationFromYtb(zhCell: string): string {
  const m = /(?:——)?\s*(《话[^》]+》)/.exec(zhCell || "");
  return m ? m[1] : "";
}

function normalizeGridToStrings(grid: string[][] | RichSheetGrid): string[][] {
  return grid.map((row) =>
    row.map((cell) => (typeof cell === "string" ? cell : cell?.text ?? "")),
  );
}

export function runExtractScriptureYtb(input: ExtractScriptureYtbInput): WorkflowRunResult {
  const { langName, rule, catalog, specialProfiles = [] } = input;
  const grid = normalizeGridToStrings(input.grid);
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);
  const noSpaceAfterColon = /^(?:zh|ja|km|my)/i.test(rule.langCode);

  // Locate header row containing 中文 / 英文最终版
  let headerIdx = 0;
  let colZh = 2;
  let colEn = 3;
  let colTarget = 10;

  for (let r = 0; r < Math.min(10, grid.length); r += 1) {
    const hdr = (grid[r] || []).map((c) => c.trim());
    const idxZh = hdr.findIndex((h) => h === "中文" || /^chinese$/i.test(h));
    const idxEn = hdr.findIndex((h) => h.includes("英文") || /^english/i.test(h));
    if (idxZh >= 0 && idxEn >= 0) {
      headerIdx = r;
      colZh = idxZh;
      colEn = idxEn;
      const idxTgt = hdr.findIndex(
        (h) => /外文|目标|译文|一道|波兰|越语/.test(h) && !h.includes("摘自") && !h.includes("姓名"),
      );
      if (idxTgt >= 0) colTarget = idxTgt;
      break;
    }
  }

  const previewRows: WorkflowRowPreview[] = [];
  const outRows = grid.map((r) => [...r]);

  for (let r = headerIdx + 1; r < grid.length; r += 1) {
    const row = grid[r] || [];
    const zh = (row[colZh] ?? "").trim();
    const en = (row[colEn] ?? "").trim();
    const existingTarget = (row[colTarget] ?? "").trim();
    if (!zh && !en) continue;

    // Skip batch section header rows like "第十五批神话选段"
    if (/第.{1,5}批神话选段/.test(zh) && !en) {
      previewRows.push({
        rowIndex: r,
        semantic: "ytb_row",
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note: "批次分组标题行",
      });
      continue;
    }

    const zhCite = extractChineseCitationFromYtb(zh);
    const enCite = /\((?:from\s+)?(The Word,\s*Vol\.[^)]+)\)\s*[.]?\s*$/i.exec(en)?.[1] ?? "";
    const bodyZh = zh.replace(/^[^：“"]+[：:]\s*/, "").replace(/\s*——?\s*《[^》]+》\s*$/, "").trim();
    const bodyEn = en.replace(/^[^:“"]+?:\s*/, "").replace(/\s*\([^)]*\)\s*[.]?\s*$/, "").trim();

    if (catalog) {
      const m = lookupGodWordsInCatalog(
        bodyZh,
        bodyEn,
        catalog,
        rule,
        specialProfiles,
        zhCite || enCite || undefined,
        { fullSentenceOnly: true },
      );
      const targetCite = formatArticleCitation(zhCite || enCite, "god_words", catalog, rule, false);
      const citeResolved = Boolean(
        !zhCite ||
          (targetCite && !targetCite.includes("[待") && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(targetCite))),
      );

      if (m.found && m.targetText) {
        const zhSpkM = /^((?:全能神说|神说|主耶稣说)[：:])/.exec(zh);
        const enSpkM = /^((?:Almighty God says|God says|The Lord Jesus says)\s*:)/i.exec(en);
        const spkKind = detectSpeakerKind(zhSpkM?.[1] ?? "全能神说：", enSpkM?.[1] ?? "Almighty God says:");
        const prefix = resolveLocalizedSpeakerPrefix(spkKind, catalog, rule) || catalog.godSaysText || "Almighty God says:";
        let rawBody = m.targetText.replace(/\[[a-z]\]/g, "").trim();
        if (prefix && rawBody.startsWith(prefix.trim())) {
          rawBody = rawBody.slice(prefix.trim().length).trim();
        }
        rawBody = stripOuterDoubleQuotes(rawBody).trim();
        rawBody = normalizeBlockInnerQuotes([rawBody], rule)[0] ?? rawBody;

        // In YTB excerpts, line 1 is `<Speaker>: "<FullQuote>".` (complete standalone sentence quote)
        // and line 2 is `<StandaloneCitation>` (without parentheses when standaloneCitationStripParens is true, e.g. Polish).
        const isStandaloneSecondLineCite = Boolean(rule.standaloneCitationStripParens);
        const formattedQuote =
          formatQuotedBlockLines([rawBody], rule, true, !isStandaloneSecondLineCite && Boolean(targetCite))[0] ??
          rawBody;
        const line1 = prefix.trim()
          ? `${prefix.trim()}${noSpaceAfterColon ? "" : " "}${formattedQuote}`
          : formattedQuote;
        const formatted = [line1, targetCite].filter(Boolean).join("\n");

        while (outRows[r].length <= colTarget) outRows[r].push("");
        outRows[r][colTarget] = formatted;
        const truncInfo = buildExtractTruncationComment(m, rule);
        previewRows.push({
          rowIndex: r,
          semantic: "ytb_row",
          status: citeResolved && !truncInfo.isTruncated ? "matched" : "warning",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: formatted,
          note: `${m.note}，并按${rule.langName}规则拼装完整原句`,
          comment: !citeResolved
            ? `摘自表未命中「${zhCite}」外文摘自，请核对；${truncInfo.text}`
            : truncInfo.text,
          commentRuns: truncInfo.runs,
        });
        continue;
      }
    }

    // Offline template formatting preview when catalog is not yet loaded
    const previewCite = zhCite ? formatArticleCitation(zhCite, "god_words", undefined, rule, false) : "";
    previewRows.push({
      rowIndex: r,
      semantic: "ytb_row",
      status: existingTarget ? "warning" : "missing",
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: existingTarget || (previewCite ? `[待补单篇正文] ${previewCite}` : ""),
      note: zhCite
        ? `已提取中文摘自「${zhCite}」，加载语种单篇库后即可自动填充外文`
        : "未检测到中文摘自标记",
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "extract-scripture",
      title: "YTB 神话选段批量提取",
      langName,
      modeLabel: catalog ? "摘神话/圣经 · YTB 选段表（已加载单篇库）" : "摘神话/圣经 · YTB 选段表（离线识别）",
      rows: previewRows,
      stats: computeStats(previewRows),
      ytbRows: outRows,
      ytbTargetColIndex: colTarget,
      isRtl: isRtlLanguage(rule),
    },
    rule,
  );
}
