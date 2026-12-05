import type { ArticleParagraph, LanguageCatalog } from "../catalog/catalog-types";
import { convertDigitsForLanguage } from "../catalog/lang-presets";
import { stripLeadingHymnNumber } from "../catalog/sheet-parsers";
import {
  type LanguageSpecialRuleProfile,
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import {
  type DocxCellSemantic,
  type DocxRun,
  type RichDocxDocument,
  isBlueColor,
  isGreenColor,
} from "../docx/docx-model";
import {
  type DocxNewComment,
  type DocxRowUpdate,
  buildUpdatedDocx,
} from "../docx/docx-writer";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import {
  formatQuotedBlockLines,
  normalizeBlockInnerQuotes,
  stripOuterDoubleQuotes,
} from "../engine/punctuation";
import {
  aggregateHymnSublinesForBlock,
  detectSilentInternalOmission,
  findArticleInCatalog,
  findBibleVerse,
  findHymnMatch,
  locateParagraphInManuscript,
  normMatchKey,
} from "../engine/text-matcher";
import type { PunctuationRule, ScriptRow } from "../types/domain";
import type {
  WorkflowRowPreview,
  WorkflowRunResult,
  WorkflowRunStats,
} from "./types";

const NO_SPACE_LANGS = new Set(["ja", "zh", "th", "lo", "km", "my"]);

export function isRtlLanguage(rule: PunctuationRule): boolean {
  return rule.langCode === "ar" || rule.langCode === "he";
}

export function isIgnorableScriptRow(row: ExtendedScriptRow): boolean {
  const ch = (row.character || "").trim().toLowerCase();
  const zh = (row.chinese || "").trim();
  const en = (row.english || "").trim();
  const tgt = (row.targetLanguage || "").trim();
  const note = (row.note || "").trim().toLowerCase();
  const compound = (row.compoundFlag || "").trim();

  const sendRem = (row.sendRemark || "").trim();
  const rem = (row.remark || "").trim();

  if (compound && /复合声|剔除|不要|skip/i.test(compound)) return true;
  if (/no need to translate/i.test(tgt)) return true;
  if (!zh && !en && !tgt) return true;
  if (ch === "intro" && !row.line) return true;
  if (ch === "subtitle" && /此经历见证由|recounting|no need to translate/i.test(`${zh} ${en} ${tgt}`)) {
    return true;
  }
  if (/^title\s*[ⅰⅱⅲiv123]/i.test(ch) && /新时代|the new age|中共暴政/i.test(`${zh} ${en}`)) {
    return true;
  }
  if (/^caption$/i.test(ch) && /资料画面|影视资料|情景再现|重点提要/i.test(zh) && /不用录制/i.test(`${note} ${rem} ${sendRem}`)) {
    return true;
  }
  return false;
}

export function joinTargetParts(parts: string[], rule: PunctuationRule): string {
  const cleaned = parts.map((p) => p.trim()).filter(Boolean);
  if (cleaned.length === 0) return "";
  if (cleaned.length === 1) return cleaned[0];
  const sep = NO_SPACE_LANGS.has(rule.langCode) ? "" : " ";
  let acc = cleaned[0];
  for (let i = 1; i < cleaned.length; i += 1) {
    const next = cleaned[i];
    if (!sep) {
      acc += next;
    } else if (/^[,.;:!?)\]»”"']/.test(next)) {
      acc += next;
    } else {
      acc += sep + next;
    }
  }
  return acc.replace(/\s{2,}/g, " ").trim();
}

export function cleanSpeakerPrefixFromZh(s: string): string {
  return (s || "").replace(/^【[^】]+】\s*/, "").trim();
}

export function cleanSpeakerPrefixFromEn(s: string): string {
  return (s || "").replace(/^(?:Host|Narration|\[NOTE\]|[A-Z][a-zA-Z\s]{1,24}):\s*/, "").trim();
}

export function similarityScore(a: string, b: string): number {
  const na = normMatchKey(a);
  const nb = normMatchKey(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1;
  if (na.includes(nb) || nb.includes(na)) {
    return Math.min(0.99, Math.min(na.length, nb.length) / Math.max(na.length, nb.length) + 0.08);
  }
  const gramsA = new Set<string>();
  const gramsB = new Set<string>();
  for (let i = 0; i < na.length - 1; i += 1) gramsA.add(na.slice(i, i + 2));
  for (let i = 0; i < nb.length - 1; i += 1) gramsB.add(nb.slice(i, i + 2));
  if (gramsA.size === 0 || gramsB.size === 0) return 0;
  let inter = 0;
  for (const g of gramsA) {
    if (gramsB.has(g)) inter += 1;
  }
  return (2 * inter) / (gramsA.size + gramsB.size);
}

export interface AlignedScriptSpan {
  rows: ExtendedScriptRow[];
  confidence: number;
}

export function alignParagraphToScriptRows(
  paraZh: string,
  paraEn: string,
  scriptRows: ExtendedScriptRow[],
  cursor: number,
  opts: { minStartScore?: number } = {},
): { span: AlignedScriptSpan; nextCursor: number } {
  const cleanZh = cleanSpeakerPrefixFromZh(paraZh);
  const cleanEn = cleanSpeakerPrefixFromEn(paraEn);
  const targetKeyZh = normMatchKey(cleanZh);
  const targetKeyEn = normMatchKey(cleanEn);
  const minStartScore = opts.minStartScore ?? 0.28;

  if ((!targetKeyZh && !targetKeyEn) || cursor >= scriptRows.length) {
    return { span: { rows: [], confidence: 0 }, nextCursor: cursor };
  }

  const findBestStartInRange = (from: number, to: number): { idx: number; score: number } => {
    let bestIdx = -1;
    let bestScore = 0;
    for (let i = from; i < to; i += 1) {
      const r = scriptRows[i];
      if (isIgnorableScriptRow(r)) continue;
      const rZh = normMatchKey(r.chinese);
      const rEn = normMatchKey(r.english);
      if (!rZh && !rEn) continue;

      let score = 0;
      if (rZh && targetKeyZh) {
        const headLen = Math.min(10, rZh.length, targetKeyZh.length);
        if (headLen >= 3 && targetKeyZh.startsWith(rZh.slice(0, headLen))) {
          score += 0.95;
        } else if (rZh.length >= 4 && targetKeyZh.includes(rZh.slice(0, Math.min(10, rZh.length)))) {
          score += 0.45;
        } else {
          score += similarityScore(rZh, targetKeyZh.slice(0, Math.max(rZh.length + 6, 20))) * 0.55;
        }
      }
      if (rEn && targetKeyEn) {
        const headLenEn = Math.min(14, rEn.length, targetKeyEn.length);
        if (headLenEn >= 4 && targetKeyEn.startsWith(rEn.slice(0, headLenEn))) {
          score += 0.95;
        } else if (rEn.length >= 6 && targetKeyEn.includes(rEn.slice(0, Math.min(16, rEn.length)))) {
          score += 0.45;
        } else {
          score += similarityScore(rEn, targetKeyEn.slice(0, Math.max(rEn.length + 12, 30))) * 0.55;
        }
      }

      score -= (i - from) * 0.005;

      if (score > bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return { idx: bestIdx, score: bestScore };
  };

  let best = findBestStartInRange(cursor, Math.min(scriptRows.length, cursor + 55));
  if (best.idx < 0 || best.score < Math.max(0.4, minStartScore)) {
    const wide = findBestStartInRange(cursor, scriptRows.length);
    if (wide.score > best.score) best = wide;
  }

  const bestStart = best.idx;
  const bestStartScore = best.score;

  if (bestStart < 0 || bestStartScore < minStartScore) {
    return { span: { rows: [], confidence: 0 }, nextCursor: cursor };
  }

  const matched: ExtendedScriptRow[] = [];
  let accZh = "";
  let accEn = "";
  let prevScore = 0;
  let endCursor = bestStart;

  for (let j = bestStart; j < Math.min(scriptRows.length, bestStart + 180); j += 1) {
    const r = scriptRows[j];
    if (isIgnorableScriptRow(r)) {
      endCursor = j + 1;
      continue;
    }

    const rZh = normMatchKey(r.chinese);
    const rEn = normMatchKey(r.english);

    // Mid-paragraph filter: skip pure on-screen graphic cards (Caption/Subtitle) or single-word backchannel interjections ("Mmm.", "嗯。")
    // that the article editor omitted from the spoken paragraph while subsequent rows continue the paragraph.
    if (matched.length > 0 && targetKeyZh.length > 16) {
      const chTrim = (r.character || "").trim();
      const fcTrim = (r.filterCategory || "").trim();
      const isGraphicCard =
        /^(?:caption|subtitle)$/i.test(chTrim) ||
        /^(?:期号|主播名|频道名|频道标题|栏目名|栏目标题|.*图解)$/.test(fcTrim);
      const isShortBackchannel =
        (rZh.length <= 3 && /^(?:嗯|哦|啊|噢)[。！，….]*$/.test((r.chinese || "").trim())) ||
        /^(?:mmm|mm-hmm|uh-huh|oh)[.!?,…]*$/i.test((r.english || "").trim());

      if (isGraphicCard || isShortBackchannel) {
        const coveredZhNow = normMatchKey(accZh).length;
        const remZhNow = targetKeyZh.slice(Math.max(0, coveredZhNow - 8));
        const inRemaining = rZh.length >= 3 && remZhNow.includes(rZh.slice(0, Math.min(8, rZh.length)));
        if (!inRemaining) {
          endCursor = j + 1;
          continue;
        }
      }
    }

    // Per-row boundary guard: once we've started matching, reject rows that belong to the NEXT paragraph
    let zhBelongs = false;
    let enBelongs = false;
    if (matched.length > 0 && (rZh.length >= 4 || rEn.length >= 6)) {
      const coveredZhLen = normMatchKey(accZh).length;
      const coveredEnLen = normMatchKey(accEn).length;
      const remZh = targetKeyZh.slice(Math.max(0, coveredZhLen - 16));
      const remEn = targetKeyEn.slice(Math.max(0, coveredEnLen - 24));

      const zhProbe = rZh.slice(0, Math.min(6, rZh.length));
      const zhProbeTail = rZh.slice(-Math.min(6, rZh.length));
      zhBelongs =
        rZh.length >= 4 &&
        remZh.length > 0 &&
        (remZh.includes(zhProbe) ||
          remZh.includes(zhProbeTail) ||
          similarityScore(rZh, remZh.slice(0, rZh.length + 36)) >= 0.42);

      const enProbe = rEn.slice(0, Math.min(10, rEn.length));
      const enProbeTail = rEn.slice(-Math.min(10, rEn.length));
      enBelongs =
        rEn.length >= 6 &&
        remEn.length > 0 &&
        (remEn.includes(enProbe) ||
          remEn.includes(enProbeTail) ||
          similarityScore(rEn, remEn.slice(0, rEn.length + 48)) >= 0.42);

      const atEndOfTarget =
        (targetKeyZh.length > 0 && coveredZhLen >= targetKeyZh.length * 0.88) ||
        (targetKeyEn.length > 0 && coveredEnLen >= targetKeyEn.length * 0.88);

      if ((atEndOfTarget && !zhBelongs && !enBelongs) || (!zhBelongs && !enBelongs && remZh.length < Math.max(8, rZh.length))) {
        break;
      }
    }

    const candZh = accZh + (r.chinese || "");
    const candEn = accEn ? `${accEn} ${r.english || ""}` : (r.english || "");
    const sZh = targetKeyZh ? similarityScore(candZh, cleanZh) : 0;
    const sEn = targetKeyEn ? similarityScore(candEn, cleanEn) : 0;
    const combined = targetKeyZh && targetKeyEn ? (sZh + sEn) / 2 : Math.max(sZh, sEn);

    const candKeyZh = normMatchKey(candZh);
    const candKeyEn = normMatchKey(candEn);
    const accRatio = targetKeyZh.length > 0 ? normMatchKey(accZh).length / targetKeyZh.length : 1;
    const exceedsSignificantly =
      (targetKeyZh.length > 10 && candKeyZh.length > targetKeyZh.length * 1.2) ||
      (targetKeyEn.length > 15 && candKeyEn.length > targetKeyEn.length * 1.2);

    if (matched.length > 0 && exceedsSignificantly && combined <= prevScore + 0.02) {
      break;
    }
    if (matched.length > 0 && !zhBelongs && accRatio >= 0.85 && combined < prevScore - 0.04) {
      break;
    }
    if (matched.length > 0 && !zhBelongs && combined < prevScore - 0.12) {
      break;
    }

    matched.push(r);
    accZh = candZh;
    accEn = candEn;
    prevScore = combined;
    endCursor = j + 1;

    if (
      (targetKeyZh.length >= 6 &&
        normMatchKey(accZh).length >= targetKeyZh.length * 0.985 &&
        normMatchKey(accZh).endsWith(targetKeyZh.slice(-Math.min(8, targetKeyZh.length)))) ||
      (!targetKeyZh &&
        targetKeyEn.length >= 10 &&
        normMatchKey(accEn).length >= targetKeyEn.length * 0.985 &&
        normMatchKey(accEn).endsWith(targetKeyEn.slice(-Math.min(12, targetKeyEn.length))))
    ) {
      break;
    }
  }

  return {
    span: { rows: matched, confidence: prevScore },
    nextCursor: endCursor,
  };
}

export function formatArticleCitation(
  rawCite: string,
  semantic: DocxCellSemantic,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
  isNextAfterLyrics = false,
): string {
  const trimmed = (rawCite || "").trim();
  if (!trimmed) return "";

  if (catalog) {
    const preferDash = isNextAfterLyrics || semantic === "hymn_lyrics";

    // 1. Check special citations table first (preferring "dash" when standalone/after-lyrics, "article" when inline)
    if (catalog.specialCitations && catalog.specialCitations.length > 0) {
      const kTrim = normMatchKey(trimmed);
      const preferredScope = preferDash ? "dash" : "article";
      const fallbackScope = preferDash ? "article" : "dash";

      const primaryMatch = catalog.specialCitations.find(
        (sc) => sc.scope === preferredScope && (normMatchKey(sc.zh) === kTrim || normMatchKey(sc.en) === kTrim),
      );
      const secondaryMatch =
        primaryMatch ??
        catalog.specialCitations.find(
          (sc) => sc.scope === fallbackScope && (normMatchKey(sc.zh) === kTrim || normMatchKey(sc.en) === kTrim),
        ) ??
        catalog.specialCitations.find(
          (sc) => normMatchKey(sc.zh) === kTrim || normMatchKey(sc.en) === kTrim,
        );
      if (secondaryMatch) {
        let out = secondaryMatch.target;
        if (!preferDash) {
          out = out.replace(/\.\s*$/, "").trim();
        }
        if (rule.standaloneCitationStripParens) {
          out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
        }
        return out;
      }

      // 1b. Template placeholder match for 《跟随羔羊唱新歌・歌名》 / Follow the Lamb and Sing New Songs, SongTitle
      const zhHymnCiteM = /跟随羔羊唱新歌[・·]\s*([^》）)\n]+)/u.exec(trimmed);
      const enHymnCiteM = /Follow the Lamb and Sing New Songs[,，]\s*([^)）\n.]+)/i.exec(trimmed);
      if (zhHymnCiteM || enHymnCiteM) {
        const subZh = zhHymnCiteM ? stripLeadingHymnNumber(zhHymnCiteM[1].trim()) : "";
        const subEn = enHymnCiteM ? stripLeadingHymnNumber(enHymnCiteM[1].trim()) : "";
        const kSubZh = normMatchKey(subZh);
        const kSubEn = normMatchKey(subEn);
        const matchedHymn = catalog.hymns.find(
          (h) =>
            (kSubZh && normMatchKey(stripLeadingHymnNumber(h.zhTitle)) === kSubZh) ||
            (kSubEn && normMatchKey(stripLeadingHymnNumber(h.enTitle)) === kSubEn),
        );
        const translatedSongTitle = matchedHymn?.targetTitle?.trim() || "";
        if (translatedSongTitle) {
          const isTemplateRow = (sc: { zh: string; en: string; target: string }) =>
            /跟随羔羊唱新歌/.test(sc.zh) && /歌名|篇名|[・·]\s*X\b/i.test(`${sc.zh} ${sc.target}`);
          const tpl =
            catalog.specialCitations.find((sc) => sc.scope === preferredScope && isTemplateRow(sc)) ??
            catalog.specialCitations.find((sc) => sc.scope === fallbackScope && isTemplateRow(sc)) ??
            catalog.specialCitations.find((sc) => isTemplateRow(sc));
          if (tpl) {
            let out = tpl.target.replace(/歌名|篇名|\bX\b/g, translatedSongTitle);
            if (!preferDash) {
              out = out.replace(/\.\s*$/, "").trim();
            }
            if (rule.standaloneCitationStripParens) {
              out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
            }
            return out;
          }
        }
      }
    }

    // 2. Check main article catalog (preferring Vol 4 shortened citations or Hymn adapted citations when applicable)
    const entry = findArticleInCatalog(catalog.articles, trimmed, trimmed, trimmed);
    if (entry) {
      const isAdaptedHymnCite =
        /摘自\s*《话/u.test(trimmed) || /\badapted\s+from\b/i.test(trimmed);
      if (isAdaptedHymnCite && entry.targetHymnCite) {
        let out = entry.targetHymnCite;
        if (preferDash && /^(?:——|—|–)/.test(trimmed) && !/^(?:——|—|–|\(|（)/.test(out)) {
          const dashPrefixM = /^([—–]+\s*)/.exec(entry.targetCite || "");
          out = `${dashPrefixM ? dashPrefixM[1] : "— "}${out}`;
        }
        if (rule.standaloneCitationStripParens) {
          out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
        }
        return out;
      }

      if (preferDash) {
        let out =
          entry.targetVol4ShortCite ||
          entry.targetCite ||
          entry.targetVol4ShortBracketCite ||
          entry.targetBracketCite ||
          trimmed;
        if (rule.standaloneCitationStripParens) {
          out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
        }
        return out;
      }
      let out =
        entry.targetVol4ShortBracketCite ||
        entry.targetBracketCite ||
        entry.targetVol4ShortCite ||
        entry.targetCite ||
        trimmed;
      out = out.replace(/\.\s*$/, "").trim();
      if (rule.standaloneCitationStripParens) {
        out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
      } else if (!/^[（(]/.test(out) && !out.startsWith("—")) {
        out = `(${out.replace(/^from\s+/i, "").trim()})`;
      }
      return out;
    }

    const pair = catalog.citations.find(
      (c) =>
        normMatchKey(c.keyZh) === normMatchKey(trimmed) ||
        normMatchKey(c.keyEn) === normMatchKey(trimmed),
    );
    if (pair) {
      let out = isNextAfterLyrics ? pair.videoEffect : pair.subtitleBand;
      if (rule.standaloneCitationStripParens) {
        out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
      }
      return out;
    }
  }

  let out = trimmed;
  if (isNextAfterLyrics) {
    if (/^from\s+/i.test(out)) {
      out = `—${out.replace(/^from\s+/i, "").trim()}`;
    } else if (/^من\s+/.test(out)) {
      out = `– ${out.replace(/^من\s+/, "").trim()}`;
    }
  } else if (/^from\s+/i.test(out)) {
    out = out.replace(/^from\s+/i, "").trim();
    if (!rule.standaloneCitationStripParens && !out.startsWith("(")) {
      out = `(${out})`;
    }
  } else if (/^من\s+/.test(out)) {
    out = out.replace(/^من\s+/, "").trim();
    if (!rule.standaloneCitationStripParens && !out.startsWith("(") && !out.startsWith("[")) {
      out = `(${out})`;
    }
  }
  if (rule.standaloneCitationStripParens) {
    out = out.replace(/^[（(]+|[)）]+$/g, "").trim();
  }
  return out;
}

export function applyArticleTypographyRules(
  text: string,
  rule: PunctuationRule,
  opts: { isTitle?: boolean; isGodWords?: boolean; isBible?: boolean; hasCitationFollowing?: boolean; isHymnLine?: boolean; digitMap?: Record<string, string> } = {},
): string {
  let out = (text || "").trim();
  if (!out) return "";

  if (opts.isHymnLine) {
    const effectiveRule = opts.digitMap ? { ...rule, nonArabicDigits: opts.digitMap } : rule;
    out = convertDigitsForLanguage(out, effectiveRule);
  }

  out = applyLanguageSpecialCleanup(out, rule.langCode, {
    isTitle: opts.isTitle,
    isBible: opts.isBible,
    isGodWords: opts.isGodWords,
    isHymnLine: opts.isHymnLine,
  });

  if (opts.isGodWords) {
    const hasCitation = opts.hasCitationFollowing ?? false;
    const prefixM = /^([^“"«„「『]+?[:：]\s*)([“"«„「『][\s\S]*)$/.exec(out);
    if (prefixM) {
      const formattedBody = formatQuotedBlockLines([prefixM[2]], rule, true, hasCitation)[0] ?? prefixM[2];
      out = `${prefixM[1].trim()} ${formattedBody}`.trim();
    } else if (/^[“"«„「『]/.test(out)) {
      out = formatQuotedBlockLines([out], rule, true, hasCitation)[0] ?? out;
    } else {
      out = normalizeBlockInnerQuotes([out], rule)[0] ?? out;
    }

    if (rule.periodInsideQuoteNotAfterCitation && hasCitation) {
      out = out.replace(/([»”"'])\s*\.$/, "$1");
    }
  }

  return out;
}

function makeProbeScriptRow(chinese: string, english: string): ScriptRow {
  return {
    rowIndex: 0,
    rawCells: [],
    line: "1",
    inTime: "",
    outTime: "",
    character: "",
    chinese,
    english,
    targetLanguage: "",
    note: "",
    remark: "",
    sendRemark: "",
    filterCategory: "",
    needExtract: "",
  };
}

function threePointProbeParagraphs(
  paragraphs: ArticleParagraph[],
  searchZh: string,
  searchEn: string,
): ArticleParagraph | null {
  const kZh = normMatchKey(searchZh);
  const kEn = normMatchKey(searchEn);

  const probesZh = [
    kZh.slice(0, 16),
    kZh.length > 32 ? kZh.slice(Math.floor(kZh.length / 2) - 8, Math.floor(kZh.length / 2) + 8) : "",
    kZh.length > 20 ? kZh.slice(-16) : "",
  ].filter((p) => p.length >= 6);

  const probesEn = [
    kEn.slice(0, 24),
    kEn.length > 48 ? kEn.slice(Math.floor(kEn.length / 2) - 12, Math.floor(kEn.length / 2) + 12) : "",
    kEn.length > 30 ? kEn.slice(-24) : "",
  ].filter((p) => p.length >= 10);

  for (const p of paragraphs) {
    const pZh = normMatchKey(p.chinese);
    const pEn = normMatchKey(p.english);
    if (probesZh.some((pr) => pZh.includes(pr)) || probesEn.some((pr) => pEn.includes(pr))) {
      return p;
    }
  }
  return null;
}

export interface GodWordsLookupResult {
  found: boolean;
  targetText: string;
  isTruncatedOrModified: boolean;
  note: string;
  comment?: string;
}

export function lookupGodWordsInCatalog(
  zh: string,
  en: string,
  catalog: LanguageCatalog,
  rule: PunctuationRule,
  specialProfiles: LanguageSpecialRuleProfile[] = [],
): GodWordsLookupResult {
  const cleanZh = zh.replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, "").trim();
  const cleanEn = en.replace(/^(?:Almighty God says|God says|The Lord Jesus says):\s*/i, "").trim();
  const hasEllipsis = /(?:……|\.\.\.|…|\[…\]|\(…\))/.test(`${cleanZh} ${cleanEn}`);

  const searchZh = stripOuterDoubleQuotes(cleanZh);
  const searchEn = stripOuterDoubleQuotes(cleanEn);

  // 0. Check Gemini AI verbatim-verified excerpt cache first (100% substring-verified against canonical .DOCX)
  if (catalog.aiVerifiedExcerpts && catalog.aiVerifiedExcerpts.size > 0) {
    const kZh = normMatchKey(searchZh);
    const kEn = normMatchKey(searchEn);
    const aiHit = (kZh && catalog.aiVerifiedExcerpts.get(kZh)) || (kEn && catalog.aiVerifiedExcerpts.get(kEn));
    if (aiHit && aiHit.targetText) {
      const cleanedTarget = applyLanguageSpecialCleanup(
        aiHit.targetText.replace(/\[[a-z]\]/g, ""),
        rule.langCode,
        { isGodWords: true },
      );
      const specialComments = collectLanguageSpecialComments(cleanedTarget, rule.langCode, {
        isTruncated: aiHit.hasEllipsisOrMod,
        isGodWords: true,
        customProfiles: specialProfiles,
      });
      const baseDetail =
        aiHit.correctionDetail ||
        (aiHit.hasEllipsisOrMod
          ? "此处含省略号截取或主语微调（已由 Gemini AI 精准定位单篇原句），请复核省略号与引号边界"
          : "");
      const modComment = baseDetail
        ? [baseDetail, ...specialComments].join("；")
        : specialComments.length > 0
          ? specialComments.join("；")
          : undefined;
      return {
        found: true,
        targetText: cleanedTarget,
        isTruncatedOrModified: aiHit.hasEllipsisOrMod,
        note: aiHit.correctionDetail
          ? `${aiHit.correctionDetail}`
          : "已通过 Gemini AI 从单篇原文精准对齐摘取（100% 原文逐字核验）",
        ...(modComment ? { comment: modComment } : {}),
      };
    }
  }

  // 0b. Multi-part lookup when explicit mid-quote ellipsis (…… / ...) is present without leading ellipsis
  if (hasEllipsis && !/^(?:……|\.\.\.|…)/.test(searchZh.trim())) {
    const zhParts = searchZh
      .split(/\s*(?:……|\.\.\.|…|\[\.\.\.\]|\(\.\.\.\)|\(…\))\s*/u)
      .map((s) => s.trim())
      .filter(Boolean);
    const enParts = searchEn
      .split(/\s*(?:……|\.\.\.|…|\[\.\.\.\]|\(\.\.\.\)|\(…\))\s*/u)
      .map((s) => s.trim())
      .filter(Boolean);
    if (zhParts.length >= 2) {
      const subTargets: string[] = [];
      let allSubFound = true;
      for (let pi = 0; pi < zhParts.length; pi += 1) {
        const subRes = lookupGodWordsInCatalog(
          zhParts[pi],
          enParts[pi] ?? "",
          catalog,
          rule,
          specialProfiles,
        );
        if (!subRes.found || !subRes.targetText) {
          allSubFound = false;
          break;
        }
        const stripped = stripOuterDoubleQuotes(
          subRes.targetText.replace(/^[^“"«„「『]{1,50}[:：]\s*/, "").replace(/\[[a-z]\]/g, ""),
        ).trim();
        subTargets.push(stripped);
      }
      if (allSubFound && subTargets.length === zhParts.length) {
        const ell = rule.ellipsis || "...";
        const joiner = NO_SPACE_LANGS.has(rule.langCode) ? ell : ` ${ell} `;
        const joined = subTargets.join(joiner).replace(/\s{2,}/g, " ");
        return {
          found: true,
          targetText: applyLanguageSpecialCleanup(joined, rule.langCode, { isGodWords: true }),
          isTruncatedOrModified: true,
          note: "检测到中间省略号，已分段精准摘取单篇对应原句并拼接省略号",
          comment: "此处涉及中间省略号分段截取，请结合中英底稿复核省略号前后边界",
        };
      }
    }
  }

  // 0c. Deterministic fallback when prose adapted into hymn/excerpt silently omits an internal speaker clause (without ……)
  if (!hasEllipsis && catalog.articleDocsCache.size > 0) {
    for (const paras of catalog.articleDocsCache.values()) {
      for (const p of paras) {
        const silentZh = detectSilentInternalOmission(searchZh, p.chinese);
        const silentEn = detectSilentInternalOmission(searchEn, p.english);
        if (!silentZh && !silentEn) continue;
        const p1Zh = silentZh?.part1 ?? "";
        const p2Zh = silentZh?.part2 ?? "";
        const p1En = silentEn?.part1 ?? "";
        const p2En = silentEn?.part2 ?? "";
        const r1 = lookupGodWordsInCatalog(p1Zh, p1En, catalog, rule, specialProfiles);
        const r2 = lookupGodWordsInCatalog(p2Zh, p2En, catalog, rule, specialProfiles);
        if (r1.found && r1.targetText && r2.found && r2.targetText) {
          const clean1 = stripOuterDoubleQuotes(r1.targetText.replace(/\[[a-z]\]/g, "")).trim();
          let clean2 = stripOuterDoubleQuotes(r2.targetText.replace(/\[[a-z]\]/g, "")).trim();
          // Strip omitted speaker intro + opening quote (e.g. "Khi ngày đó đến, Ta tin sẽ có một số người nói: “") when English part2 has none
          if (!/[:：]\s*[“"«„]/.test(p2En) && /^[^“"«„「『:：]{2,90}[:：]\s*[“"«„「『]/.test(clean2)) {
            clean2 = clean2.replace(/^[^“"«„「『:：]{2,90}[:：]\s*[“"«„「『]\s*/u, "").trim();
          }
          const pChar = rule.sentencePeriodChar ?? ".";
          if (pChar && /[。.]\s*$/.test(p2Zh || p2En) && /\p{L}$/u.test(clean2)) {
            clean2 = `${clean2}${pChar}`;
          }
          const joiner = NO_SPACE_LANGS.has(rule.langCode) ? "" : " ";
          const omittedHint = silentEn?.omittedSource || silentZh?.omittedSource || "";
          return {
            found: true,
            targetText: applyLanguageSpecialCleanup(`${clean1}${joiner}${clean2}`.trim(), rule.langCode, {
              isGodWords: true,
            }),
            isTruncatedOrModified: true,
            note: `检测到单篇改编省去中间过渡语，已对照英文自动删去并闭合引号（需人工核对）`,
            comment: `自动纠正说明：原单篇含英文已省去的中间过渡语「${omittedHint}」及引号，已对照英文同步删去，请人工检查确认`,
          };
        }
      }
    }
  }

  const probeRow = makeProbeScriptRow(searchZh, searchEn);

  let bestTitle = "";
  let bestTarget = "";
  let bestEn = "";
  let bestIsPartial = false;
  let fromFellowship = false;

  // 1. Primary: single-article manuscripts (单篇优先)
  for (const [articleUrl, paras] of catalog.articleDocsCache.entries()) {
    const loc = locateParagraphInManuscript(paras, [probeRow]);
    if (loc && (loc.matchedText || loc.fullParagraphTarget)) {
      const catEntry = catalog.articles.find((a) => a.docUrl === articleUrl);
      bestTitle = catEntry?.zhTitle || articleUrl;
      bestTarget = loc.matchedText || loc.fullParagraphTarget;
      bestEn = loc.fullParagraphEn;
      bestIsPartial = loc.isPartial || loc.truncatedStart;
      break;
    }
  }

  // 2. Three-point (head/mid/tail) probing across single-article manuscripts (for head-truncated quotes)
  if (!bestTarget) {
    for (const [articleUrl, paras] of catalog.articleDocsCache.entries()) {
      const hit = threePointProbeParagraphs(paras, searchZh, searchEn);
      if (hit && hit.target.trim()) {
        const catEntry = catalog.articles.find((a) => a.docUrl === articleUrl);
        bestTitle = catEntry?.zhTitle || articleUrl;
        bestTarget = hit.target.trim();
        bestEn = hit.english;
        bestIsPartial = true;
        break;
      }
    }
  }

  // 3. Fallback: G-column fellowship / scattered fragments cache (零散片段/神的交通)
  if (!bestTarget && catalog.fellowshipDocsCache) {
    for (const [docUrl, paras] of catalog.fellowshipDocsCache.entries()) {
      const loc = locateParagraphInManuscript(paras, [probeRow]);
      if (loc && (loc.matchedText || loc.fullParagraphTarget)) {
        bestTitle = `零散片段/神的交通 (${docUrl})`;
        bestTarget = loc.matchedText || loc.fullParagraphTarget;
        bestEn = loc.fullParagraphEn;
        bestIsPartial = loc.isPartial || loc.truncatedStart;
        fromFellowship = true;
        break;
      }
      const hit = threePointProbeParagraphs(paras, searchZh, searchEn);
      if (hit && hit.target.trim()) {
        bestTitle = `零散片段/神的交通 (${docUrl})`;
        bestTarget = hit.target.trim();
        bestEn = hit.english;
        bestIsPartial = true;
        fromFellowship = true;
        break;
      }
    }
  }

  if (!bestTarget) {
    return {
      found: false,
      targetText: "",
      isTruncatedOrModified: hasEllipsis,
      note: "云端单篇库及零散片段库均未命中该段神话，请核对篇目链接",
      comment: "单篇神话库未命中此段，请人工确认篇目或版本",
    };
  }

  const normDocEn = normMatchKey(searchEn);
  const normLibEn = normMatchKey(bestEn);
  const ratio = normLibEn ? normDocEn.length / normLibEn.length : 1;
  const looksTruncated = hasEllipsis || bestIsPartial || (normDocEn.length > 15 && ratio < 0.82);

  if (looksTruncated) {
    // Deterministic sentence-window crop fallback when AI excerpt cache was bypassed/offline and searchEn is a clean contiguous slice of bestEn
    let croppedFallback = bestTarget;
    if (!hasEllipsis && normDocEn.length >= 24 && normLibEn.length > normDocEn.length * 1.25) {
      const splitSents = (s: string) =>
        s
          .replace(/\s+/g, " ")
          .trim()
          .split(/(?<=[.!?。！？])\s+(?=[“"«„(（\p{Lu}\u4e00-\u9fa5])/u)
          .map((x) => x.trim())
          .filter(Boolean);
      const enSents = splitSents(bestEn);
      const tgtSents = splitSents(bestTarget);
      if (enSents.length >= 4 && tgtSents.length >= 4) {
        const headProbe = normDocEn.slice(0, Math.min(28, normDocEn.length));
        const tailProbe = normDocEn.slice(-Math.min(28, normDocEn.length));
        const sStart = enSents.findIndex((s) => normMatchKey(s).includes(headProbe));
        let sEnd = -1;
        for (let idx = enSents.length - 1; idx >= Math.max(0, sStart); idx -= 1) {
          if (normMatchKey(enSents[idx]).includes(tailProbe)) {
            sEnd = idx;
            break;
          }
        }
        if (sStart >= 0 && sEnd >= sStart && (sStart > 0 || sEnd < enSents.length - 1)) {
          const tStart =
            enSents.length === tgtSents.length
              ? sStart
              : Math.min(tgtSents.length - 1, Math.round((sStart / enSents.length) * tgtSents.length));
          const tEnd =
            sEnd === enSents.length - 1
              ? tgtSents.length - 1
              : enSents.length === tgtSents.length
                ? sEnd
                : Math.max(tStart, Math.min(tgtSents.length - 1, Math.round(((sEnd + 1) / enSents.length) * tgtSents.length) - 1));
          const candidateSlice = tgtSents.slice(tStart, tEnd + 1).join(" ").trim();
          if (candidateSlice.length >= 20) {
            croppedFallback = candidateSlice;
          }
        }
      }
    }

    const specialComments = collectLanguageSpecialComments(croppedFallback, rule.langCode, {
      isTruncated: true,
      isGodWords: true,
      customProfiles: specialProfiles,
    });
    const baseComment = "此处涉及神话截取或主语调整，请结合中英底稿核对外文截取边界";
    return {
      found: true,
      targetText: applyLanguageSpecialCleanup(croppedFallback.replace(/\[[a-z]\]/g, ""), rule.langCode, { isGodWords: true }),
      isTruncatedOrModified: true,
      note: `${fromFellowship ? "零散片段/神的交通：" : ""}检测到神话截取/改主语，已标注批注提醒核对`,
      comment: [baseComment, ...specialComments].join("；"),
    };
  }

  let prefix = "";
  if (/^全能神说[：:]/.test(zh) || /^Almighty God says:/i.test(en)) {
    prefix = catalog.godSaysText || "Almighty God says:";
  } else if (/^神说[：:]/.test(zh) || /^God says:/i.test(en)) {
    prefix = catalog.commonFixedTerms.get("神说：") || catalog.godSaysText || "God says:";
  }

  const cleanedTarget = applyLanguageSpecialCleanup(bestTarget.replace(/\[[a-z]\]/g, ""), rule.langCode, { isGodWords: true });
  const formattedBody =
    formatQuotedBlockLines([stripOuterDoubleQuotes(cleanedTarget)], rule, true, true)[0] ?? cleanedTarget;
  const formatted = prefix ? `${prefix.trim()} ${formattedBody}`.trim() : formattedBody;

  const extraComments = collectLanguageSpecialComments(formatted, rule.langCode, {
    isGodWords: true,
    customProfiles: specialProfiles,
  });

  return {
    found: true,
    targetText: formatted,
    isTruncatedOrModified: false,
    note: fromFellowship
      ? `已从零散片段/神的交通匹配更新`
      : `已从单篇库「${bestTitle}」匹配更新`,
    ...(extraComments.length > 0 ? { comment: extraComments.join("；") } : {}),
  };
}

export interface BibleLookupResult {
  found: boolean;
  targetText: string;
  targetCitationRef?: string;
  note: string;
  fromOnlineBible: boolean;
  bibleSource?: string;
  comment?: string;
}

const CATHOLIC_NAME_MARKERS_RE = /玛窦|若望|马尔谷|路加福音.*天主|创世纪.*天主|宗徒大事录|默示录/;

function extractBibleRefHint(zh: string, en: string): string {
  const enParen = /\(([^()]+?\d+\s*:\s*\d+[^()]*)\)/.exec(en || "");
  if (enParen) return enParen[1].trim();
  const enPlain = /\b([1-3]?\s*[A-Za-z][A-Za-z\s]{1,20}\s+\d+\s*:\s*\d+(?:\s*[-–—]\s*\d+)?)/.exec(en || "");
  if (enPlain) return enPlain[1].trim();
  const zhParen = /[（(]([^()（）]+?\d+\s*:\s*\d+[^()（）]*)[)）]/.exec(zh || "");
  if (zhParen) return zhParen[1].trim();
  const zhPlain = /([\u4e00-\u9fa5]{1,8}\s*\d+\s*:\s*\d+(?:\s*[-–—]\s*\d+)?)/.exec(zh || "");
  return zhPlain ? zhPlain[1].trim() : "";
}

function capitalizeLeadingLetterIfNeeded(text: string, refEn: string): string {
  const cleanEn = stripOuterDoubleQuotes(refEn || "").trim();
  if (!text || !/^\p{Lu}/u.test(cleanEn)) return text;
  return text.replace(/^(\s*[«„“""'‘‚]?\s*)(\p{Ll})/u, (_m, lead: string, ch: string) => `${lead}${ch.toUpperCase()}`);
}

function maybeSlicePartialBibleClause(
  fullTargetVerse: string,
  quotedZh: string,
  quotedEn: string,
  entriesPool: Array<{ chinese: string; english: string; targetText: string }>,
  aiCache?: Map<string, { targetText: string; hasEllipsisOrMod: boolean; correctionDetail?: string }>,
): string {
  const cleanQZh = stripOuterDoubleQuotes(quotedZh.replace(/[（(][^()（）]*\d+\s*[:：]\s*\d+[^()（）]*[)）]/g, "")).trim();
  const cleanQEn = stripOuterDoubleQuotes(quotedEn.replace(/\([^()]*\d+\s*:\s*\d+[^()]*\)/g, "")).trim();
  const kZh = normMatchKey(cleanQZh);
  const kEn = normMatchKey(cleanQEn);

  if (aiCache && aiCache.size > 0) {
    const aiHit = (kZh ? aiCache.get(kZh) : undefined) ?? (kEn ? aiCache.get(kEn) : undefined);
    if (aiHit?.targetText) {
      return capitalizeLeadingLetterIfNeeded(aiHit.targetText.trim(), cleanQEn);
    }
  }

  if (kEn.length < 10) return fullTargetVerse;
  const matchedEntry = entriesPool.find((e) => {
    const ee = normMatchKey(e.english);
    return ee.length > kEn.length * 1.35 && ee.endsWith(kEn.slice(-Math.min(24, kEn.length)));
  });
  if (!matchedEntry) return fullTargetVerse;

  // When the English quote starts right after ":" or ";" in the full verse (e.g. "depart from Me, you that work iniquity")
  const semiOrColonIdx = Math.max(fullTargetVerse.lastIndexOf("; "), fullTargetVerse.lastIndexOf(": "));
  if (semiOrColonIdx > 6 && semiOrColonIdx < fullTargetVerse.length * 0.72) {
    const tail = fullTargetVerse.slice(semiOrColonIdx + 2).trim();
    if (tail.length >= 10) {
      return capitalizeLeadingLetterIfNeeded(tail, cleanQEn);
    }
  }
  return fullTargetVerse;
}

export function lookupBibleInCatalog(
  zh: string,
  en: string,
  catalog: LanguageCatalog,
  specialProfiles: LanguageSpecialRuleProfile[] = [],
): BibleLookupResult {
  const refHint = extractBibleRefHint(zh, en);
  const bodyZh = (zh || "").replace(/[（(][^()（）]*\d+\s*[:：]\s*\d+[^()（）]*[)）]/g, "").replace(refHint, "").trim() || zh;
  const bodyEn = (en || "").replace(/\([^()]*\d+\s*:\s*\d+[^()]*\)/g, "").replace(refHint, "").trim() || en;
  const probe = makeProbeScriptRow(bodyZh, bodyEn);
  const preferCatholic =
    CATHOLIC_NAME_MARKERS_RE.test(zh) &&
    Boolean(catalog.catholicBibleEntries && catalog.catholicBibleEntries.length > 0);

  // Tier 1: Catholic Bible (when Catholic markers appear) or Copyright-free Bible Library
  const primaryPool = preferCatholic ? catalog.catholicBibleEntries! : catalog.bibleEntries;
  const m1 = findBibleVerse(primaryPool, refHint || `${zh} ${en}`, [probe]);
  if (m1 && m1.text) {
    const sliced = maybeSlicePartialBibleClause(m1.text, bodyZh, bodyEn, primaryPool, catalog.aiVerifiedExcerpts);
    const cleaned = applyLanguageSpecialCleanup(sliced, catalog.rule.langCode, { isBible: true });
    const comments = collectLanguageSpecialComments(`${cleaned} ${zh} ${en}`, catalog.rule.langCode, {
      isBible: true,
      fromOnlineBible: /圣经网|online/i.test(m1.source ?? ""),
      bibleSource: m1.source,
      customProfiles: specialProfiles,
    });
    return {
      found: true,
      targetText: cleaned,
      ...(m1.targetCitationRef ? { targetCitationRef: m1.targetCitationRef } : {}),
      note: preferCatholic
        ? `已匹配天主教圣经 ${m1.targetCitationRef || ""}`.trim()
        : `已匹配圣经库 ${m1.targetCitationRef || ""}`.trim(),
      fromOnlineBible: /圣经网|online/i.test(m1.source ?? ""),
      bibleSource: m1.source,
      ...(comments.length > 0 ? { comment: comments.join("；") } : {}),
    };
  }

  // Tier 2: Online Bible backup sheet (在线圣经网备选表 — always emits comment)
  if (catalog.onlineBibleEntries && catalog.onlineBibleEntries.length > 0) {
    const m2 = findBibleVerse(catalog.onlineBibleEntries, refHint || `${zh} ${en}`, [probe]);
    if (m2 && m2.text) {
      const sliced = maybeSlicePartialBibleClause(
        m2.text,
        bodyZh,
        bodyEn,
        catalog.onlineBibleEntries,
        catalog.aiVerifiedExcerpts,
      );
      const cleaned = applyLanguageSpecialCleanup(sliced, catalog.rule.langCode, { isBible: true });
      const comments = collectLanguageSpecialComments(`${cleaned} ${zh} ${en}`, catalog.rule.langCode, {
        isBible: true,
        fromOnlineBible: true,
        bibleSource: m2.source || "圣经网",
        customProfiles: specialProfiles,
      });
      return {
        found: true,
        targetText: cleaned,
        ...(m2.targetCitationRef ? { targetCitationRef: m2.targetCitationRef } : {}),
        note: `圣经库缺失，已从圣经网备选表匹配 ${m2.targetCitationRef || ""}`.trim(),
        fromOnlineBible: true,
        bibleSource: m2.source || "圣经网",
        comment: comments.join("；"),
      };
    }
  }

  // Tier 3: Fallback scan across loaded canonical single-article manuscripts when the same Bible verse is quoted inside God's words
  const cvM = /(\d+)\s*:\s*(\d+)/.exec(refHint);
  const kProbeZh = normMatchKey(stripOuterDoubleQuotes(bodyZh));
  const kProbeEn = normMatchKey(stripOuterDoubleQuotes(bodyEn));
  if (cvM && catalog.articleDocsCache.size > 0 && (kProbeZh.length >= 5 || kProbeEn.length >= 10)) {
    const chap = cvM[1];
    const verse = cvM[2];
    const refInTargetRe = new RegExp(
      `([’'‘»”"])\\s*\\(([^()\\n]{1,28}?\\b${chap}\\s*[,:：]\\s*)(?:\\d+\\s*[-–—]\\s*)?${verse}\\b([^()\\n]*)\\)`,
      "u",
    );
    for (const paras of catalog.articleDocsCache.values()) {
      for (const p of paras) {
        const hitZh = kProbeZh.length >= 5 && normMatchKey(p.chinese).includes(kProbeZh);
        const hitEn = kProbeEn.length >= 10 && normMatchKey(p.english).includes(kProbeEn);
        if (!hitZh && !hitEn) continue;
        const mRef = refInTargetRe.exec(p.target);
        if (!mRef || mRef.index === undefined) continue;
        const localizedRef = `(${mRef[2]}${verse}${mRef[3]})`;
        const beforeRef = p.target.slice(0, mRef.index);
        const semiOrColon = Math.max(beforeRef.lastIndexOf("; "), beforeRef.lastIndexOf(": "), beforeRef.lastIndexOf("‚"), beforeRef.lastIndexOf("„"));
        if (semiOrColon >= 0) {
          const rawClause = beforeRef.slice(semiOrColon + (beforeRef[semiOrColon] === ";" || beforeRef[semiOrColon] === ":" ? 2 : 1)).trim();
          if (rawClause.length >= 6) {
            const capClause = capitalizeLeadingLetterIfNeeded(rawClause, bodyEn);
            return {
              found: true,
              targetText: applyLanguageSpecialCleanup(capClause, catalog.rule.langCode, { isBible: true }),
              targetCitationRef: localizedRef,
              note: `已从同篇神话单篇内引用的经文提取 ${localizedRef}`,
              fromOnlineBible: false,
            };
          }
        }
      }
    }
  }

  return {
    found: false,
    targetText: "",
    note: "圣经库与圣经网备选表均未命中该章节",
    fromOnlineBible: false,
    comment: "圣经库未命中，请人工检索并留意圣经来源及耶和华神名批注",
  };
}

export function lookupHymnLineInCatalog(
  zh: string,
  en: string,
  catalog: LanguageCatalog,
  rule: PunctuationRule,
): { found: boolean; targetText: string; note: string } {
  const probe = makeProbeScriptRow(zh, en);
  const effectiveRule = catalog.digitMap ? { ...rule, nonArabicDigits: catalog.digitMap } : rule;
  const hymn = findHymnMatch(catalog.hymns, `${zh} ${en}`);
  if (hymn) {
    const lines = aggregateHymnSublinesForBlock(hymn.lines, [probe]);
    if (lines && lines[0]) {
      return {
        found: true,
        targetText: convertDigitsForLanguage(lines[0], effectiveRule),
        note: `已匹配诗歌《${hymn.zhTitle || hymn.enTitle}》`,
      };
    }
  }

  for (const h of catalog.hymns) {
    const lines = aggregateHymnSublinesForBlock(h.lines, [probe]);
    if (lines && lines[0]) {
      return {
        found: true,
        targetText: convertDigitsForLanguage(lines[0], effectiveRule),
        note: `已匹配诗歌《${h.zhTitle || h.enTitle}》`,
      };
    }
  }

  return { found: false, targetText: "", note: "诗歌库未命中该句" };
}

export function lookupHymnTitleInCatalog(
  zh: string,
  en: string,
  catalog: LanguageCatalog,
  rule: PunctuationRule,
): { found: boolean; targetText: string; note: string } {
  const stripNum = (s: string) =>
    (s || "")
      .replace(/^(?:诗歌|Hymn)\s*\d+\s*[:：\-—.]?\s*/i, "")
      .replace(/^\d+[\s.、．\-—]+/, "")
      .replace(/^[《“"«]+|[》”"»]+$/g, "")
      .trim();
  const kZh = normMatchKey(stripNum(zh));
  const kEn = normMatchKey(stripNum(en));
  for (const h of catalog.hymns) {
    if (!h.targetTitle || h.zhTitle === "__collection__") continue;
    const hZh = normMatchKey(stripNum(h.zhTitle));
    const hEn = normMatchKey(stripNum(h.enTitle));
    if ((kZh && hZh === kZh) || (kEn && hEn === kEn)) {
      const cleaned = applyLanguageSpecialCleanup(
        stripNum(h.targetTitle),
        rule.langCode,
        { isTitle: true },
      );
      return {
        found: true,
        targetText: cleaned,
        note: `已从诗歌表更新歌名《${h.zhTitle || h.enTitle}》`,
      };
    }
  }
  return { found: false, targetText: "", note: "诗歌表未命中该歌名" };
}

export function computeStats(rows: WorkflowRowPreview[]): WorkflowRunStats {
  let matchedCount = 0;
  let warningCount = 0;
  let missingCount = 0;
  let skippedCount = 0;
  let commentCount = 0;
  for (const r of rows) {
    if (r.status === "matched") matchedCount += 1;
    else if (r.status === "warning") warningCount += 1;
    else if (r.status === "missing") missingCount += 1;
    else if (r.status === "skipped") skippedCount += 1;
    if (r.comment?.trim()) commentCount += 1;
  }
  return {
    totalRows: rows.length,
    matchedCount,
    warningCount,
    missingCount,
    skippedCount,
    commentCount,
  };
}

export function hasIgnoredGreenStyle(doc: RichDocxDocument, rowIndex: number): boolean {
  const row = doc.rows[rowIndex];
  if (!row) return false;
  return row.cells.some((c) => c.hasGreen || c.colors.some((col) => isGreenColor(col)));
}

export function cellHasBlueStyle(doc: RichDocxDocument, rowIndex: number, colIndex = 0): boolean {
  const cell = doc.rows[rowIndex]?.cells[colIndex];
  if (!cell) return false;
  return cell.hasBlue || cell.colors.some((col) => isBlueColor(col));
}

export async function exportWorkflowResultToDocx(result: WorkflowRunResult): Promise<Uint8Array> {
  if (!result.sourceDocx) {
    throw new Error("当前运行结果没有关联源 Word 文档，无法导出 .docx");
  }
  const rtl = result.isRtl;
  const typo = getLanguageTypographySpec(result.langName);
  const rowUpdates: DocxRowUpdate[] = [];
  const comments: DocxNewComment[] = [];

  for (const row of result.rows) {
    const srcRow = result.sourceDocx.rows[row.rowIndex];
    const isTitle = row.semantic === "title";
    const isAuthor = row.semantic === "author";
    const isCitation = row.semantic === "citation";
    const titleIsBlue = isTitle && Boolean(srcRow?.cells[1]?.hasBlue || srcRow?.cells[0]?.hasBlue || !srcRow);
    const isBlue =
      titleIsBlue ||
      isCitation ||
      row.semantic === "god_words" ||
      row.semantic === "hymn_title" ||
      row.semantic === "hymn_lyrics" ||
      row.semantic === "ellipsis" ||
      row.semantic === "bible";
    const isBold =
      isTitle ||
      row.semantic === "god_words" ||
      row.semantic === "hymn_title" ||
      row.semantic === "hymn_lyrics";
    const defaultBodySz =
      result.workflowId === "report-to-article" && srcRow?.cells[1]?.maxSzHalfPt
        ? srcRow.cells[1].maxSzHalfPt
        : typo.bodyHalfPt;
    const szHalfPt = isTitle
      ? typo.titleHalfPt
      : isAuthor
        ? typo.authorHalfPt
        : isCitation
          ? typo.citationHalfPt
          : defaultBodySz;

    const pPrSource = srcRow?.cells[1]?.firstPPrXml ?? srcRow?.cells[0]?.firstPPrXml;
    const upd: DocxRowUpdate = { rowIndex: row.rowIndex };
    let changed = false;

    if (row.chineseAfter !== undefined) {
      upd.col0 = {
        text: row.chineseAfter,
        isBlue,
        isBold: isTitle || row.semantic === "god_words" || row.semantic === "hymn_title",
        szHalfPt,
        ...(srcRow?.cells[0]?.firstPPrXml ? { pPrXml: srcRow.cells[0].firstPPrXml } : {}),
      };
      changed = true;
    }
    if (row.englishAfter !== undefined) {
      upd.col1 = {
        text: row.englishAfter,
        isBlue,
        isBold: isTitle || row.semantic === "god_words" || row.semantic === "hymn_title",
        szHalfPt,
        ...(srcRow?.cells[1]?.firstPPrXml ? { pPrXml: srcRow.cells[1].firstPPrXml } : {}),
      };
      changed = true;
    }
    const isExpandTo3 = result.sourceDocx.tableColumnCount === 2;
    const isUnchangedExisting3Col =
      !isExpandTo3 &&
      result.workflowId !== "extract-scripture" &&
      (row.status === "skipped" ||
        (Boolean(row.targetBefore) &&
          row.targetAfter === row.targetBefore &&
          (!row.targetRuns || row.targetRuns.length === 0)));

    const shouldWriteCol2 =
      !isUnchangedExisting3Col &&
      (Boolean(row.targetAfter) ||
        isExpandTo3 ||
        (row.status === "skipped" && Boolean(srcRow?.cells[2]?.text)));

    if (shouldWriteCol2) {
      const runsMatchText = Boolean(
        row.targetRuns &&
          row.targetRuns.length > 0 &&
          normMatchKey(row.targetRuns.map((r) => r.text).join("")) === normMatchKey(row.targetAfter || ""),
      );
      const effectiveBold =
        row.semantic === "ellipsis" ? Boolean(srcRow?.cells[0]?.hasBold) : isBold;
      upd.col2 = {
        ...(runsMatchText ? { runs: row.targetRuns } : {}),
        text: row.targetAfter,
        isBlue,
        isBold: effectiveBold,
        szHalfPt,
        rtl,
        font: typo.fontFamily,
        ...(pPrSource ? { pPrXml: pPrSource } : {}),
      };
      changed = true;
    }

    if (changed) rowUpdates.push(upd);
    if (row.comment?.trim()) {
      comments.push({
        rowIndex: row.rowIndex,
        colIndex: 2,
        text: row.comment.trim(),
      });
    }
  }

  return buildUpdatedDocx(result.sourceDocx, rowUpdates, comments, {
    expandTo3Columns: result.sourceDocx.tableColumnCount === 2,
    dropEnglishColumn: Boolean(result.dropEnglishColumn),
  });
}

function healStringPunctuation(text: string, rule: PunctuationRule): { text: string; healedCount: number } {
  if (!text) return { text, healedCount: 0 };
  let out = text;
  let healedCount = 0;

  const applyRe = (re: RegExp, repl: string) => {
    const next = out.replace(re, repl);
    if (next !== out) {
      healedCount += 1;
      out = next;
    }
  };

  // 1. Strip stray single-article footnote markers [a]..[z]
  applyRe(/\[[a-z]\]/g, "");

  // 2. Collapse duplicate period after closing paren: ").." or "). ." -> ")."
  applyRe(/([)）])\s*\.\s*\.(?!\.)/g, "$1.");

  // 3. Remove stray period immediately after ?” or !” (e.g. sao?”. -> sao?”)
  applyRe(/([!?！？][”"»“」』])\s*\.(?!\.)/gu, "$1");

  // 4. Collapse accidental double period ".." (never touching 3-dot "...")
  applyRe(/(?<!\.)\.\.(?!\.)/g, ".");
  applyRe(/。。+/g, "。");

  // 5. Quote-period outside self-heal when close quote is unambiguous (” or »)
  if (
    rule.periodMode === "outside" &&
    !rule.periodInsideQuoteNotAfterCitation &&
    (rule.doubleClose.trim() === "”" || rule.doubleClose.trim() === "»")
  ) {
    const cq = rule.doubleClose.trim();
    const escCq = cq.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    // Before inline citation: ." (Cite). -> " (Cite).
    applyRe(new RegExp(`(?<!\\.)\\.\\s*${escCq}(\\s*\\([^()\\n]+\\)\\.)`, "gu"), `${cq}$1`);
    // Standalone quote end: ." -> ".
    applyRe(new RegExp(`(?<!\\.)\\.${escCq}(?!\\s*\\()(\\s*\\.?)`, "gu"), `${cq}.`);
  }

  return { text: out, healedCount };
}

function healTargetRuns(runs: DocxRun[], rule: PunctuationRule): { runs: DocxRun[]; healedCount: number } {
  const cloned = runs.map((r) => ({ ...r }));
  let healedCount = 0;
  const closeQ = rule.doubleClose.trim();

  for (let i = 0; i < cloned.length; i += 1) {
    const cur = cloned[i];
    const stripped = cur.text.replace(/\[[a-z]\]/g, "");
    if (stripped !== cur.text) {
      cur.text = stripped;
      healedCount += 1;
    }

    const nxt = i + 1 < cloned.length ? cloned[i + 1] : undefined;
    if (!nxt) continue;

    // Cross-run ").." heal: citation run ending with ")." followed by trailing run starting with "."
    if (/[)）]\.\s*$/.test(cur.text) && /^\s*\.(?!\.)/.test(nxt.text)) {
      cur.text = cur.text.replace(/\.\s*$/, "");
      healedCount += 1;
    }

    // Cross-run accidental ".." heal
    if (/(?<!\.)\.$/.test(cur.text) && /^\.(?!\.)/.test(nxt.text)) {
      cur.text = cur.text.slice(0, -1);
      healedCount += 1;
    }

    // Cross-run outside-period heal: bold quote body ending with "." followed by closing quote run
    if (
      rule.periodMode === "outside" &&
      !rule.periodInsideQuoteNotAfterCitation &&
      closeQ &&
      /(?<!\.)\.$/.test(cur.text) &&
      nxt.text.trimStart().startsWith(closeQ)
    ) {
      cur.text = cur.text.slice(0, -1);
      const afterClose = i + 2 < cloned.length ? cloned[i + 2] : undefined;
      const hasCitationRunAfter = Boolean(afterClose && /^\s*[（(]/.test(afterClose.text));
      if (!hasCitationRunAfter && !nxt.text.includes(".")) {
        const idx = nxt.text.indexOf(closeQ) + closeQ.length;
        nxt.text = `${nxt.text.slice(0, idx)}.${nxt.text.slice(idx)}`;
      }
      healedCount += 1;
    }
  }

  return { runs: cloned, healedCount };
}

/**
 * Post-assembly self-inspection & deterministic auto-heal across all workflows:
 * 1. Auto-heals duplicate periods `)..` / `..`, `?”\.`, `[a]` footnote tags, and `.”` vs `”.` placement.
 * 2. Audits quote balance, stray Chinese characters in non-CJK output, and lowercase quote starts after `: “`.
 */
export function finalizeAndSelfCheckWorkflowResult(
  result: WorkflowRunResult,
  rule: PunctuationRule,
): WorkflowRunResult {
  const openQ = rule.doubleOpen.trim();
  const closeQ = rule.doubleClose.trim();
  const isDistinctQuotePair = Boolean(openQ && closeQ && openQ !== closeQ);
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);

  for (const row of result.rows) {
    const hasRuns = Boolean(row.targetRuns && row.targetRuns.length > 0);
    if ((!row.targetAfter && !hasRuns) || row.status === "skipped" || row.status === "missing") continue;

    if (row.targetRuns && row.targetRuns.length > 0) {
      const healedR = healTargetRuns(row.targetRuns, rule);
      row.targetRuns = healedR.runs;
      const joinedFromRuns = row.targetRuns.map((r) => r.text).join("").trim();
      const healedS = healStringPunctuation(joinedFromRuns, rule);
      row.targetAfter = healedS.text;
    } else {
      const healedS = healStringPunctuation(row.targetAfter, rule);
      row.targetAfter = healedS.text;
    }

    // Auto-heal missing sentence-final period on hymn_lyrics / dialogue when both Chinese & English end with period
    const pChar = rule.sentencePeriodChar ?? ".";
    if (
      pChar &&
      (row.semantic === "hymn_lyrics" || row.semantic === "dialogue") &&
      !row.targetAfter.includes("[待") &&
      /[。.]\s*[”"']?$/.test((row.chinese || "").trim()) &&
      /\.\s*[”"']?$/.test((row.english || "").trim()) &&
      /\p{L}$/u.test(row.targetAfter.trim())
    ) {
      row.targetAfter = `${row.targetAfter.trim()}${pChar}`;
      if (row.targetRuns && row.targetRuns.length > 0) {
        row.targetRuns[row.targetRuns.length - 1].text = `${row.targetRuns[row.targetRuns.length - 1].text.trimEnd()}${pChar}`;
      }
    }

    // Skip warning audits if row already contains unresolved "[待...]" placeholders
    if (row.targetAfter.includes("[待")) continue;

    const auditWarnings: string[] = [];

    // Audit 1: Unbalanced outer double quotes (only when source English/Chinese itself wasn't intentionally unclosed)
    if (isDistinctQuotePair && openQ.length === 1 && closeQ.length === 1) {
      const countChar = (s: string, ch: string) => [...s].filter((c) => c === ch).length;
      const tgtOpen = countChar(row.targetAfter, openQ);
      const tgtClose = countChar(row.targetAfter, closeQ);
      const zhBalanced = countChar(row.chinese, "“") === countChar(row.chinese, "”");
      if (tgtOpen !== tgtClose && zhBalanced) {
        auditWarnings.push(`自检提醒：左右双引号数量不闭合（左 ${tgtOpen} / 右 ${tgtClose}），请核对引号边界`);
      }
    }

    // Audit 2: Stray Chinese characters or 《》 in non-CJK target language
    if (!isCjkTarget && /[\u4e00-\u9fa5《》]/.test(row.targetAfter)) {
      auditWarnings.push("自检提醒：外文输出仍含未替换的中文字符或书名号，请核对");
    }

    // Audit 3: Lowercase letter right after `: “` when English quote starts with an uppercase letter
    if (openQ && /[:：]\s*["“«„][A-Z]/.test(row.english || "")) {
      const escOpen = openQ.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const lowQuoteRe = new RegExp(`[:：]\\s*${escOpen}\\s*(\\p{Ll})`, "u");
      if (lowQuoteRe.test(row.targetAfter)) {
        auditWarnings.push("自检提醒：引文开头为小写字母，疑漏截句首词，请核对单篇原句开头");
      }
    }

    if (auditWarnings.length > 0) {
      if (row.status === "matched") row.status = "warning";
      const msg = auditWarnings.join("；");
      row.note = row.note ? `${row.note}；${msg}` : msg;
      row.comment = row.comment ? `${row.comment}；${msg}` : msg;
    }
  }

  // Sync healed ytbRows if present
  if (result.ytbRows && result.ytbTargetColIndex !== undefined) {
    for (const row of result.rows) {
      const rGrid = result.ytbRows[row.rowIndex];
      if (rGrid && row.targetAfter && rGrid[result.ytbTargetColIndex] !== undefined) {
        rGrid[result.ytbTargetColIndex] = row.targetAfter;
      }
    }
  }

  result.stats = computeStats(result.rows);
  return result;
}
