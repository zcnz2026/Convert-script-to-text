import type { ArticleParagraph, LanguageCatalog } from "../catalog/catalog-types";
import { sanitizeSentencePeriodChar } from "../catalog/config-template";
import { convertDigitsForLanguage } from "../catalog/lang-presets";
import { stripLeadingHymnNumber } from "../catalog/sheet-parsers";
import {
  type LanguageSpecialRuleProfile,
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
  resolveSpecialRuleProfile,
} from "../catalog/special-rules";
import {
  type DocxCellSemantic,
  type DocxRun,
  type RichDocxDocument,
  isBlueColor,
  isGreenColor,
} from "../docx/docx-model";
import {
  type DocxDiffRowUpdate,
  type DocxNewComment,
  type DocxRowUpdate,
  type StandaloneTrilingualRow,
  buildStandaloneTrilingualDocx,
  buildTrackChangesDiffDocx,
  buildUpdatedDocx,
} from "../docx/docx-writer";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import {
  applyLanguagePunctuationRegexCleanups,
  applyLanguagePunctuationRegexCleanupsToRuns,
  inspectTextWithLanguagePunctRegex,
} from "../engine/punct-regex-checker";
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
  matchBestParagraphSpan,
  normMatchKey,
} from "../engine/text-matcher";
import type { PunctuationRule, ScriptRow } from "../types/domain";
import type {
  WorkflowRowPreview,
  WorkflowRunResult,
  WorkflowRunStats,
} from "./types";

const NO_SPACE_LANGS = new Set(["ja", "zh", "lo", "km", "my"]);

export function isRtlLanguage(rule: PunctuationRule): boolean {
  return rule.langCode === "ar" || rule.langCode === "he";
}

export function getSafePeriodChar(rule: PunctuationRule): string {
  return sanitizeSentencePeriodChar(rule.sentencePeriodChar, ".");
}

export function resolveStandalone12DotEllipsis(rule: PunctuationRule): string {
  const code = (rule.langCode || "").toLowerCase();
  if (code === "vi" || code === "hr" || code === "pl" || code === "sr") return "(…)";
  if (code === "ko" || code === "ja") return "……";
  if (code === "fr" || code === "es" || code === "pt" || code === "it" || code === "nl" || code === "el" || code === "bg") {
    return "[…]";
  }
  if (code === "hy") return "…";
  return "............";
}

const KO_BIBLE_BOOK_ABBR: Array<[RegExp, string]> = [
  [/^(?:创世记|创|genesis|gen\.?)$/i, "창"],
  [/^(?:出埃及记|出|exodus|exod?\.?)$/i, "출"],
  [/^(?:利未记|利|leviticus|lev\.?)$/i, "레"],
  [/^(?:民数记|民|numbers|num\.?)$/i, "민"],
  [/^(?:申命记|申|deuteronomy|deut?\.?)$/i, "신"],
  [/^(?:约书亚记|书|joshua|josh?\.?)$/i, "수"],
  [/^(?:士师记|士|judges|judg?\.?)$/i, "삿"],
  [/^(?:路得记|得|ruth)$/i, "룻"],
  [/^(?:撒母耳记上|撒上|1\s*samuel|1\s*sam\.?)$/i, "삼상"],
  [/^(?:撒母耳记下|撒下|2\s*samuel|2\s*sam\.?)$/i, "삼하"],
  [/^(?:列王纪上|王上|1\s*kings|1\s*kgs\.?)$/i, "왕상"],
  [/^(?:列王纪下|王下|2\s*kings|2\s*kgs\.?)$/i, "왕하"],
  [/^(?:历代志上|代上|1\s*chronicles|1\s*chr\.?)$/i, "대상"],
  [/^(?:历代志下|代下|2\s*chronicles|2\s*chr\.?)$/i, "대하"],
  [/^(?:以斯拉记|拉|ezra)$/i, "스"],
  [/^(?:尼希米记|尼|nehemiah|neh\.?)$/i, "느"],
  [/^(?:以斯帖记|斯|esther|esth?\.?)$/i, "에"],
  [/^(?:约伯记|伯|job)$/i, "욥"],
  [/^(?:诗篇|诗|psalms?|ps\.?)$/i, "시"],
  [/^(?:箴言|箴|proverbs|prov?\.?)$/i, "잠"],
  [/^(?:传道书|传|ecclesiastes|eccl?\.?)$/i, "전"],
  [/^(?:雅歌|歌|song\s+of\s+(?:solomon|songs)|song)$/i, "아"],
  [/^(?:以赛亚书|赛|isaiah|isa\.?)$/i, "사"],
  [/^(?:耶利米书|耶|jeremiah|jer\.?)$/i, "렘"],
  [/^(?:耶利米哀歌|哀|lamentations|lam\.?)$/i, "애"],
  [/^(?:以西结书|结|ezekiel|ezek?\.?)$/i, "겔"],
  [/^(?:但以理书|但|daniel|dan\.?)$/i, "단"],
  [/^(?:何西阿书|何|hosea|hos\.?)$/i, "호"],
  [/^(?:约珥书|珥|joel)$/i, "욜"],
  [/^(?:阿摩司书|摩|amos)$/i, "암"],
  [/^(?:俄巴底亚书|俄|obadiah|obad?\.?)$/i, "옵"],
  [/^(?:约拿书|拿|jonah|jon\.?)$/i, "욘"],
  [/^(?:弥迦书|弥|micah|mic\.?)$/i, "미"],
  [/^(?:那鸿书|鸿|nahum|nah\.?)$/i, "나"],
  [/^(?:哈巴谷书|哈|habakkuk|hab\.?)$/i, "합"],
  [/^(?:西番雅书|番|zephaniah|zeph?\.?)$/i, "습"],
  [/^(?:哈该书|该|haggai|hag\.?)$/i, "학"],
  [/^(?:撒迦利亚书|亚|zechariah|zech?\.?)$/i, "슥"],
  [/^(?:玛拉基书|玛|malachi|mal\.?)$/i, "말"],
  [/^(?:马太福音|玛窦福音|太|matthew|matt?\.?)$/i, "마"],
  [/^(?:马可福音|马尔谷福音|可|mark|mk\.?)$/i, "막"],
  [/^(?:路加福音|路|luke|lk\.?)$/i, "눅"],
  [/^(?:约翰福音|若望福音|约|john|jn\.?)$/i, "요"],
  [/^(?:使徒行传|宗徒大事录|徒|acts)$/i, "행"],
  [/^(?:罗马书|罗|romans|rom\.?)$/i, "롬"],
  [/^(?:哥林多前书|林前|1\s*corinthians|1\s*cor\.?)$/i, "고전"],
  [/^(?:哥林多后书|林后|2\s*corinthians|2\s*cor\.?)$/i, "고후"],
  [/^(?:加拉太书|加|galatians|gal\.?)$/i, "갈"],
  [/^(?:以弗所书|弗|ephesians|eph\.?)$/i, "엡"],
  [/^(?:腓立比书|腓|philippians|phil\.?)$/i, "빌"],
  [/^(?:歌罗西书|西|colossians|col\.?)$/i, "골"],
  [/^(?:帖撒罗尼迦前书|帖前|1\s*thessalonians|1\s*thess?\.?)$/i, "살전"],
  [/^(?:帖撒罗尼迦后书|帖后|2\s*thessalonians|2\s*thess?\.?)$/i, "살후"],
  [/^(?:提摩太前书|提前|1\s*timothy|1\s*tim\.?)$/i, "딤전"],
  [/^(?:提摩太后书|提后|2\s*timothy|2\s*tim\.?)$/i, "딤후"],
  [/^(?:提多书|多|titus|tit\.?)$/i, "딛"],
  [/^(?:腓利门书|门|philemon|phlm?\.?)$/i, "몬"],
  [/^(?:希伯来书|来|hebrews|heb\.?)$/i, "히"],
  [/^(?:雅各书|雅|james|jas\.?)$/i, "약"],
  [/^(?:彼得前书|彼前|1\s*peter|1\s*pet\.?)$/i, "벧전"],
  [/^(?:彼得后书|彼后|2\s*peter|2\s*pet\.?)$/i, "벧후"],
  [/^(?:约翰一书|约壹|约一|1\s*john|1\s*jn\.?)$/i, "요일"],
  [/^(?:约翰二书|约贰|约二|2\s*john|2\s*jn\.?)$/i, "요이"],
  [/^(?:约翰三书|约叁|约三|3\s*john|3\s*jn\.?)$/i, "요삼"],
  [/^(?:犹大书|犹|jude)$/i, "유"],
  [/^(?:启示录|默示录|启|revelation|rev\.?)$/i, "계"],
];

export function localizeBibleCitationFallback(rawZhOrEnCite: string, langCode: string): string {
  const clean = (rawZhOrEnCite || "")
    .trim()
    .replace(/^[（(]+|[)）.\s]+$/g, "")
    .trim();
  if (!clean) return "";
  const m = /^(.+?)\s*(\d+\s*[:：,]\s*\d+(?:\s*[-–—~]\s*\d+)?)$/.exec(clean);
  if (!m) return `(${clean})`;
  const bookRaw = m[1].trim();
  const chapVerse = m[2].replace(/\s+/g, "").replace("：", ":");
  if ((langCode || "").toLowerCase() === "ko") {
    const koVerse = chapVerse.replace(/[-–—]/g, "~");
    for (const [rx, koBook] of KO_BIBLE_BOOK_ABBR) {
      if (rx.test(bookRaw)) {
        return `(${koBook} ${koVerse})`;
      }
    }
  }
  return `(${bookRaw} ${chapVerse.replace(/[-–—]/g, "-")})`;
}

export function isIgnorableScriptRow(row: ExtendedScriptRow): boolean {
  const ch = (row.character || "").trim().toLowerCase();
  const zh = (row.chinese || "").trim();
  const en = (row.english || "").trim();
  const tgt = (row.targetLanguage || "").trim();
  const note = (row.note || "").trim().toLowerCase();
  const compound = (row.compoundFlag || "").trim();
  const subRem = (row.subtitleRemark || "").trim();

  const sendRem = (row.sendRemark || "").trim();
  const rem = (row.remark || "").trim();

  // Only ignore explicit backchannel / exclusion flags (NOT editorial instructions like "特殊处理：结尾加句号")
  if (compound && !/特殊处理/.test(compound) && /(?:^|[，,;\s])(?:复合声|附和声|剔除|不要|skip)(?:$|[，,;\s])/i.test(compound)) {
    return true;
  }
  // Ignore un-subtitled short backchannel interjections & sighs marked "不出字幕" in 字幕备注
  if (
    /不出字幕/.test(subRem) &&
    (zh.length <= 6 ||
      /^(?:是|是的|嗯|哦|啊|噢|唉|好|对|阿们)[。！!，,….\s]*$/.test(zh) ||
      /^(?:\(?sigh\)?|yes|yeah|mmm|mm-hmm|uh-huh|oh)[.!?,…\s]*$/i.test(en))
  ) {
    return true;
  }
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

export function joinTargetParts(
  parts: string[],
  rule: PunctuationRule,
  sourceEnParts?: string[],
  sourceZhParts?: string[],
): string {
  const noSpace = NO_SPACE_LANGS.has(rule.langCode);
  const cleanSinglePart = (raw: string): string => {
    let s = (raw ?? "").trim();
    if (!s) return "";
    s = s.replace(/@/g, "").replace(/(?<!:)\s*\/\/\s*/g, noSpace || rule.langCode === "th" ? "" : " ");
    s = s.replace(/\s*\r?\n\s*/g, noSpace ? "" : " ");
    return rule.langCode === "th" ? s.replace(/ {3,}/g, "  ").trim() : s.replace(/ {2,}/g, " ").trim();
  };

  const pairs: Array<{ tgt: string; en: string; zh: string }> = [];
  for (let i = 0; i < parts.length; i += 1) {
    const t = cleanSinglePart(parts[i] ?? "");
    if (!t) continue;
    pairs.push({
      tgt: t,
      en: (sourceEnParts?.[i] ?? "").trim(),
      zh: (sourceZhParts?.[i] ?? "").trim(),
    });
  }
  if (pairs.length === 0) return "";
  if (pairs.length === 1) return pairs[0].tgt;

  if (rule.langCode === "th") {
    let acc = pairs[0].tgt;
    for (let i = 1; i < pairs.length; i += 1) {
      const prevEn = pairs[i - 1].en;
      const prevZh = pairs[i - 1].zh;
      const prevTgt = pairs[i - 1].tgt;
      const nextTgt = pairs[i].tgt;
      // Per ★各语种特殊点.xlsx: Thai uses double space when English/Chinese ends a sentence (. ! ? 。 ！ ？), single space otherwise
      const endsSent =
        /[.!?][”"’')]?$/.test(prevEn) ||
        /[。！？][”"’'）)]?$/.test(prevZh) ||
        /[!?][”"’')]?$/.test(prevTgt);
      if (/\s$/.test(acc) || /^\s/.test(nextTgt)) {
        acc = `${acc.trimEnd()}${endsSent ? "  " : " "}${nextTgt.trimStart()}`;
      } else {
        acc += `${endsSent ? "  " : " "}${nextTgt}`;
      }
    }
    return acc.replace(/ {3,}/g, "  ").trim();
  }

  const sep = noSpace ? "" : " ";
  let acc = pairs[0].tgt;
  for (let i = 1; i < pairs.length; i += 1) {
    const next = pairs[i].tgt;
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
  opts: { minStartScore?: number; nextAnchor?: { zh?: string; en?: string } } = {},
): { span: AlignedScriptSpan; nextCursor: number } {
  const cleanZh = cleanSpeakerPrefixFromZh(paraZh);
  const cleanEn = cleanSpeakerPrefixFromEn(paraEn);
  const targetKeyZh = normMatchKey(cleanZh);
  const targetKeyEn = normMatchKey(cleanEn);
  const nextAnchorZh = normMatchKey(cleanSpeakerPrefixFromZh(opts.nextAnchor?.zh || ""));
  const nextAnchorEn = normMatchKey(cleanSpeakerPrefixFromEn(opts.nextAnchor?.en || ""));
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
      const fcTrim = (r.filterCategory || "").trim();
      if (
        targetKeyZh.length > 12 &&
        rZh.length < targetKeyZh.length * 0.4 &&
        /^(?:caption|subtitle)$/i.test((r.character || "").trim()) &&
        /^(?:期号|主播名|频道名|频道标题|栏目名|栏目标题|.*国家名|.*人名|.*图解)$/.test(fcTrim)
      ) {
        continue;
      }

      let score = 0;
      const isShortAffirmRow =
        (rZh.length >= 1 && rZh.length <= 3 && /^(?:是|是的|是啊|有|有的|对|对的|好|没错|确实|阿们)$/.test(rZh)) ||
        /^(?:yes|yeah|yep|right|indeed|true|sure|amen)$/.test(rEn);
      const paraStartsWithAffirm =
        /^(?:是啊|是的|是|有|对|没错|确实|阿们)/.test(targetKeyZh) ||
        /^(?:yes|yeah|yep|right|indeed|true|sure|amen)/.test(targetKeyEn);

      if (isShortAffirmRow && paraStartsWithAffirm) {
        let nextNonIgn: ExtendedScriptRow | undefined;
        for (let nk = i + 1; nk < Math.min(scriptRows.length, i + 4); nk += 1) {
          if (!isIgnorableScriptRow(scriptRows[nk]) && (normMatchKey(scriptRows[nk].chinese) || normMatchKey(scriptRows[nk].english))) {
            nextNonIgn = scriptRows[nk];
            break;
          }
        }
        const nextRZh = nextNonIgn ? normMatchKey(nextNonIgn.chinese) : "";
        const nextREn = nextNonIgn ? normMatchKey(nextNonIgn.english) : "";
        const strippedTargetZh = targetKeyZh.replace(/^(?:是啊|是的|是|有的|有|对的|对|没错|确实|阿们)/, "");
        const strippedTargetEn = targetKeyEn.replace(/^(?:yes|yeah|yep|right|indeed|true|sure|amen)/, "");
        const zhFollowMatches =
          nextRZh.length >= 3 && strippedTargetZh.startsWith(nextRZh.slice(0, Math.min(6, nextRZh.length)));
        const enFollowMatches =
          nextREn.length >= 5 && strippedTargetEn.startsWith(nextREn.slice(0, Math.min(10, nextREn.length)));
        if (zhFollowMatches || enFollowMatches) {
          score += 2.25;
        }
      }

      if (rZh && targetKeyZh) {
        const headLen = Math.min(10, rZh.length, targetKeyZh.length);
        if (headLen >= 3 && targetKeyZh.startsWith(rZh.slice(0, headLen))) {
          score += 0.95;
        } else if (headLen >= 1 && headLen <= 2 && targetKeyZh.startsWith(rZh)) {
          // Short opening affirmation/response ("是的。", "有。", "对。", "好。", "不。") followed immediately by continuation row!
          let nextNonIgn: ExtendedScriptRow | undefined;
          for (let nk = i + 1; nk < Math.min(scriptRows.length, i + 4); nk += 1) {
            if (!isIgnorableScriptRow(scriptRows[nk]) && normMatchKey(scriptRows[nk].chinese)) {
              nextNonIgn = scriptRows[nk];
              break;
            }
          }
          const nextRZh = nextNonIgn ? normMatchKey(nextNonIgn.chinese) : "";
          const afterShortZh = targetKeyZh.slice(rZh.length);
          if (nextRZh.length >= 3 && afterShortZh.startsWith(nextRZh.slice(0, Math.min(6, nextRZh.length)))) {
            score += 1.05;
          } else {
            score += 0.4;
          }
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
        } else if (headLenEn >= 2 && headLenEn <= 3 && targetKeyEn.startsWith(rEn)) {
          let nextNonIgnEn: ExtendedScriptRow | undefined;
          for (let nk = i + 1; nk < Math.min(scriptRows.length, i + 4); nk += 1) {
            if (!isIgnorableScriptRow(scriptRows[nk]) && normMatchKey(scriptRows[nk].english)) {
              nextNonIgnEn = scriptRows[nk];
              break;
            }
          }
          const nextREn = nextNonIgnEn ? normMatchKey(nextNonIgnEn.english) : "";
          const afterShortEn = targetKeyEn.slice(rEn.length);
          if (nextREn.length >= 5 && afterShortEn.startsWith(nextREn.slice(0, Math.min(10, nextREn.length)))) {
            score += 1.05;
          } else {
            score += 0.35;
          }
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
    // Require high confidence (>= 0.72) when jumping > 80 rows ahead so unaligned headings never leap to the end of the script
    const isFarJump = wide.idx - cursor > 80;
    if (wide.score > best.score && (!isFarJump || wide.score >= 0.72)) {
      best = wide;
    }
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
        /^(?:期号|主播名|频道名|频道标题|栏目名|栏目标题|.*国家名|.*人名|.*图解)$/.test(fcTrim);
      const isShortBackchannel =
        (rZh.length <= 4 && /^(?:嗯|哦|啊|噢|是的?|对|好|阿们|感谢神)[。！!，,….?？]*$/.test((r.chinese || "").trim())) ||
        /^(?:mmm|mm-hmm|uh-huh|oh|yes|yeah|right|amen|thank god)[.!?,…]*$/i.test((r.english || "").trim());

      if (isGraphicCard || isShortBackchannel) {
        const coveredZhNow = normMatchKey(accZh).length;
        const remZhNow = targetKeyZh.slice(Math.max(0, coveredZhNow - 4));
        const coveredEnNow = normMatchKey(accEn).length;
        const remEnNow = targetKeyEn.slice(Math.max(0, coveredEnNow - 6));
        const inRemaining =
          (rZh.length >= 1 && remZhNow.includes(rZh.slice(0, Math.min(8, rZh.length)))) ||
          (rEn.length >= 2 && remEnNow.includes(rEn.slice(0, Math.min(10, rEn.length))));
        if (!inRemaining) {
          endCursor = j + 1;
          continue;
        }
      }
    }

    // Hard next-paragraph anchor barrier: never swallow a row that clearly opens the NEXT paragraph!
    if (matched.length > 0 && (nextAnchorZh.length >= 5 || nextAnchorEn.length >= 10)) {
      const hitsNextZh =
        nextAnchorZh.length >= 5 &&
        rZh.length >= 4 &&
        nextAnchorZh.startsWith(rZh.slice(0, Math.min(8, rZh.length, nextAnchorZh.length))) &&
        !targetKeyZh.endsWith(rZh.slice(-Math.min(6, rZh.length)));
      const hitsNextEn =
        nextAnchorEn.length >= 10 &&
        rEn.length >= 8 &&
        nextAnchorEn.startsWith(rEn.slice(0, Math.min(14, rEn.length, nextAnchorEn.length))) &&
        !targetKeyEn.endsWith(rEn.slice(-Math.min(10, rEn.length)));
      if (hitsNextZh || hitsNextEn) {
        break;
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
          similarityScore(rZh, remZh.slice(0, rZh.length + 36)) >= 0.45);

      const enProbe = rEn.slice(0, Math.min(12, rEn.length));
      const enProbeTail = rEn.slice(-Math.min(12, rEn.length));
      enBelongs =
        rEn.length >= 6 &&
        remEn.length > 0 &&
        (remEn.includes(enProbe) ||
          remEn.includes(enProbeTail) ||
          similarityScore(rEn, remEn.slice(0, rEn.length + 48)) >= 0.64);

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
        normMatchKey(accZh).length >= targetKeyZh.length * 0.85 &&
        normMatchKey(accZh).endsWith(targetKeyZh.slice(-Math.min(8, targetKeyZh.length)))) ||
      (!targetKeyZh &&
        targetKeyEn.length >= 10 &&
        normMatchKey(accEn).length >= targetKeyEn.length * 0.85 &&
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

      if (rule.langCode === "en") {
        const enT = (entry.enTitle || "").trim().replace(/\.\s*$/, "");
        const rawDash = (entry.targetVol4ShortCite || entry.targetCite || "").trim();
        const rawBrk = (entry.targetVol4ShortBracketCite || entry.targetBracketCite || "").trim();
        const dashLooksEn = /\bThe Word\b/i.test(rawDash);
        const brkLooksEn = /\bThe Word\b/i.test(rawBrk);
        if (preferDash) {
          if (dashLooksEn) return rawDash;
          if (brkLooksEn) return `—${rawBrk.replace(/^[（(]+|[)）.\s]+$/g, "")}`;
          if (/^(?:—|–|-|\()?\s*The Word,/i.test(enT)) {
            return `—${enT.replace(/^(?:—|–|-|\()\s*|[)）.\s]+$/g, "")}`;
          }
        } else {
          if (brkLooksEn) return rawBrk.replace(/\.\s*$/, "").trim();
          if (dashLooksEn) return `(${rawDash.replace(/^[—–\-\s]+|[.\s]+$/g, "")})`;
          if (/^(?:—|–|-|\()?\s*The Word,/i.test(enT)) {
            return `(${enT.replace(/^(?:—|–|-|\()\s*|[)）.\s]+$/g, "")})`;
          }
        }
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

    const pair = (catalog.citations ?? []).find(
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
  const hit = matchBestParagraphSpan(paragraphs, searchZh, searchEn);
  return hit ? hit.paragraph : null;
}

export interface QuoteTruncationDetail {
  hasHeadCrop: boolean;
  hasTailCrop: boolean;
  hasMidEllipsis: boolean;
  fullSentenceTarget: string;
  croppedTarget: string;
  deletedTargetPrefix: string;
  deletedTargetSuffix: string;
  fullSentenceEn: string;
  deletedEnPrefix: string;
  deletedEnSuffix: string;
  deletedZhPrefix: string;
  deletedZhSuffix: string;
}

export function cropTrilingualParagraphToQuoteBoundaries(
  fullTarget: string,
  fullEn: string,
  fullZh: string,
  searchEn: string,
  searchZh: string,
  opts?: { isBeforeEllipsis?: boolean; fullSentenceOnly?: boolean },
): { target: string; chinese: string; english: string; truncationDetail?: QuoteTruncationDetail } {
  const normDocEn = normMatchKey(searchEn);
  const normLibEn = normMatchKey(fullEn);
  const normDocZh = normMatchKey(searchZh);
  const normLibZh = normMatchKey(fullZh);
  const isThaiTarget = /[\u0E00-\u0E7F]/.test(fullTarget);

  let workingZh = fullZh.replace(/\[[a-z]\]/g, "").replace(/\s+/g, " ").trim();
  let workingEn = fullEn.replace(/\[[a-z]\]/g, "").replace(/\s+/g, " ").trim();
  let workingTgt = isThaiTarget
    ? fullTarget.replace(/\[[a-z]\]/g, "").replace(/[\r\n\t]+/g, " ").replace(/ {3,}/g, "  ").trim()
    : fullTarget.replace(/\[[a-z]\]/g, "").replace(/\s+/g, " ").trim();
  const tgtSentJoiner = isThaiTarget ? "  " : " ";

  // Strip leading numbered item marker (e.g. "3. " / "3) ") when neither quoted ZH nor EN starts with an item number
  if (
    !/^(?:[（(]?[一二三四五六七八九十\d]+[)）、.．]|\d+\s)/.test(stripOuterDoubleQuotes(searchZh).trim()) &&
    !/^(?:[(]?\d+[).]\s|[IVX]+\.\s)/i.test(stripOuterDoubleQuotes(searchEn).trim()) &&
    /^\d+\.\s+\p{L}/u.test(workingTgt)
  ) {
    workingTgt = workingTgt.replace(/^\d+\.\s+/, "").trim();
  }

  // Fast Path 0: If Chinese already spans the entire matched paragraph from opening clause to closing clause
  // (zero head/tail sentences omitted in Chinese!), do NOT crop — avoids false cropping when old draft English length differs slightly from revised English!
  if (
    normDocZh.length >= 12 &&
    normLibZh.length > 0 &&
    (normDocZh === normLibZh ||
      (normLibZh.startsWith(normDocZh.slice(0, Math.min(10, normDocZh.length))) &&
        normLibZh.endsWith(normDocZh.slice(-Math.min(10, normDocZh.length))) &&
        Math.abs(normLibZh.length - normDocZh.length) <= Math.max(6, Math.round(normDocZh.length * 0.08))))
  ) {
    return { target: workingTgt, chinese: workingZh, english: workingEn };
  }

  // Step A: Bilingual sentence-window slicing (supports 3-column ZH+EN+Target AND 2-column ZH+Target, including Thai double-space & \p{Lo} scripts!)
  const splitSents = (s: string) => {
    if (/[\u0E00-\u0E7F]/.test(s)) {
      return s
        .split(/(?:(?<=[!?][”"’')）]?)\s+| {2,})/u)
        .map((x) => x.trim())
        .filter(Boolean);
    }
    return s
      .split(/(?:(?<=[.!?。！？։।។။][”"»“'’）)]?)\s+(?=[“"«„'‘(（\p{Lu}\p{Lo}\d])|(?<=[\u055E\u055C][^\s։.!?]{0,16}[։:])\s+(?=[«“"(\p{Lu}\d]))/u)
      .map((x) => x.trim())
      .filter(Boolean);
  };
  const splitZhSents = (s: string) =>
    s
      .split(/(?<=[。！？!?][”"»“'’）)]?)\s*/u)
      .map((x) => x.trim())
      .filter(Boolean);

  const tgtSents = splitSents(workingTgt);
  const enSents = workingEn ? splitSents(workingEn) : [];
  const zhSents = workingZh ? splitZhSents(workingZh) : [];
  const qEnSents = searchEn ? splitSents(stripOuterDoubleQuotes(searchEn)) : [];
  const qZhSents = searchZh ? splitZhSents(stripOuterDoubleQuotes(searchZh)) : [];

  const mapRefWindowToTarget = (
    refSents: string[],
    rStart: number,
    rEnd: number,
  ): { tStart: number; tEnd: number } => {
    const mapOne = (rIdx: number, isEnd: boolean): number => {
      if (rIdx === 0 && !isEnd) return 0;
      if (rIdx >= refSents.length - 1 && isEnd) return tgtSents.length - 1;
      const sameTotalSents = refSents.length === tgtSents.length;
      const totalRef = Math.max(1, refSents.reduce((acc, s) => acc + s.length, 0));
      const totalTgt = Math.max(1, tgtSents.reduce((acc, s) => acc + s.length, 0));
      const refChars = refSents.slice(0, isEnd ? rIdx + 1 : rIdx).reduce((acc, s) => acc + s.length, 0);
      const targetRatio = refChars / totalRef;
      const refPunct = /[?？][”"»“'’）)]?$/.test(refSents[rIdx] ?? "")
        ? "?"
        : /[!！][”"»“'’）)]?$/.test(refSents[rIdx] ?? "")
          ? "!"
          : ".";
      const refSentShare = (refSents[rIdx]?.length ?? 0) / totalRef;
      const adjRefIdx = isEnd ? rIdx + 1 : rIdx - 1;
      const hasAdjRef = adjRefIdx >= 0 && adjRefIdx < refSents.length;
      const adjRefShare = hasAdjRef ? (refSents[adjRefIdx]?.length ?? 0) / totalRef : 0;
      let bestT = 0;
      let bestDist = Infinity;
      let cumTgt = 0;
      for (let ti = 0; ti < tgtSents.length; ti += 1) {
        if (isEnd) cumTgt += tgtSents[ti].length;
        const r = cumTgt / totalTgt;
        const tgtPunct = /[?？][”"»“'’）)]?$/.test(tgtSents[ti])
          ? "?"
          : /[!！][”"»“'’）)]?$/.test(tgtSents[ti])
            ? "!"
            : ".";
        const punctBonus = isEnd && tgtPunct === refPunct ? -0.018 : 0;
        const tgtSentShare = tgtSents[ti].length / totalTgt;
        const lenPenalty = Math.abs(tgtSentShare - refSentShare) * 0.55;
        const adjTgtIdx = isEnd ? ti + 1 : ti - 1;
        const adjPenalty =
          hasAdjRef && adjTgtIdx >= 0 && adjTgtIdx < tgtSents.length
            ? Math.abs(tgtSents[adjTgtIdx].length / totalTgt - adjRefShare) * 0.25
            : 0;
        const sameIdxBonus = sameTotalSents && ti === rIdx ? -0.005 : 0;
        const dist = Math.abs(r - targetRatio) + punctBonus + lenPenalty + adjPenalty + sameIdxBonus;
        if (dist < bestDist) {
          bestDist = dist;
          bestT = ti;
        }
        if (!isEnd) cumTgt += tgtSents[ti].length;
      }
      return bestT;
    };
    const tS = mapOne(rStart, false);
    let tE = Math.max(tS, mapOne(rEnd, true));
    // Symmetrically preserve or exclude trailing parenthetical congregation responses (e.g. "(Sì.)", "(No, non lo erano.)", "(Diedero la vita.)")
    const quoteEndsWithParen =
      /[（(][^()（）]{1,45}[)）]\s*[”"»』'.。!?]*$/u.test((searchZh || "").trim()) ||
      /\([^()]{1,65}\)\s*[”"»'.!?]*$/u.test((searchEn || "").trim());
    const isStandaloneParenSent = (sent: string | undefined) =>
      Boolean(sent && /^[（(][^()（）]{1,65}[)）][.!?。！？]?$/u.test(sent.trim()));
    if (quoteEndsWithParen && !/[)）][.!?。！？]?$/u.test(tgtSents[tE] ?? "") && isStandaloneParenSent(tgtSents[tE + 1])) {
      tE += 1;
    } else if (!quoteEndsWithParen && tE > tS && isStandaloneParenSent(tgtSents[tE])) {
      tE -= 1;
    }
    return { tStart: tS, tEnd: tE };
  };

  if (tgtSents.length >= 2) {
    let slicedByEn = false;
    if (enSents.length >= 2 && normDocEn.length >= 14 && normLibEn.length > normDocEn.length) {
      const headProbes = [
        normDocEn.slice(0, Math.min(24, normDocEn.length)),
        normDocEn.length >= 42 ? normDocEn.slice(18, 42) : "",
        ...(normDocEn.length < 24 ? [normDocEn.slice(0, Math.min(14, normDocEn.length))] : []),
      ].filter((p) => p.length >= 10);
      const tailProbes = [
        normDocEn.slice(-Math.min(24, normDocEn.length)),
        normDocEn.length >= 42 ? normDocEn.slice(-42, -18) : "",
        ...(normDocEn.length < 24 ? [normDocEn.slice(-Math.min(14, normDocEn.length))] : []),
      ].filter((p) => p.length >= 10);

      let sStart = -1;
      let sStartLiteral = false;
      for (const hp of headProbes) {
        for (let idx = 0; idx < enSents.length; idx += 1) {
          const curNormLen = normMatchKey(enSents[idx]).length;
          const winHere = normMatchKey(enSents.slice(idx, idx + 3).join(" "));
          const pos = winHere.indexOf(hp);
          if (pos >= 0 && pos < Math.max(1, curNormLen)) {
            sStart = idx;
            sStartLiteral = true;
            break;
          }
        }
        if (sStart >= 0) break;
      }

      // Fuzzy sentence-similarity fallback for sStart when draft opening sentence was revised (e.g. "I, too, hope to forget..." vs "I also hope to forget...")
      if (sStart < 0 && qEnSents.length > 0) {
        const qHead1 = qEnSents[0];
        const qHead2 = qEnSents.slice(0, 2).join(" ");
        let bestIdx = -1;
        let bestSim = 0;
        for (let idx = 0; idx < enSents.length; idx += 1) {
          const cand1 = enSents[idx];
          const candPostColon = cand1.includes(":") ? cand1.slice(cand1.indexOf(":") + 1).trim() : cand1;
          const cand2 = enSents.slice(idx, idx + 2).join(" ");
          const s1 = Math.max(similarityScore(qHead1, cand1), similarityScore(qHead1, candPostColon));
          const sim = qEnSents.length >= 2 ? Math.max(s1, s1 * 0.65 + similarityScore(qHead2, cand2) * 0.35) : s1;
          if (sim > bestSim) {
            bestSim = sim;
            bestIdx = idx;
          }
        }
        if (bestSim >= 0.36) sStart = bestIdx;
      }

      let sEnd = -1;
      let sEndLiteral = false;
      for (const tp of tailProbes) {
        for (let idx = enSents.length - 1; idx >= Math.max(0, sStart); idx -= 1) {
          const prevSentsNormLen = normMatchKey(enSents.slice(Math.max(0, idx - 2), idx).join(" ")).length;
          const winHere = normMatchKey(enSents.slice(Math.max(0, idx - 2), idx + 1).join(" "));
          const lastPos = winHere.lastIndexOf(tp);
          if (lastPos >= 0 && lastPos + tp.length > prevSentsNormLen) {
            sEnd = idx;
            sEndLiteral = true;
            break;
          }
        }
        if (sEnd >= 0) break;
      }

      // Fuzzy sentence-similarity fallback for sEnd when draft closing sentence was revised
      if (sEnd < 0 && qEnSents.length > 0) {
        const qTail1 = qEnSents[qEnSents.length - 1];
        const qTail2 = qEnSents.slice(-2).join(" ");
        let bestIdx = -1;
        let bestSim = 0;
        for (let idx = Math.max(0, sStart); idx < enSents.length; idx += 1) {
          const cand1 = enSents[idx];
          const cand2 = enSents.slice(Math.max(0, idx - 1), idx + 1).join(" ");
          const s1 = similarityScore(qTail1, cand1);
          const sim = qEnSents.length >= 2 ? Math.max(s1, s1 * 0.65 + similarityScore(qTail2, cand2) * 0.35) : s1;
          if (sim > bestSim) {
            bestSim = sim;
            bestIdx = idx;
          }
        }
        if (bestSim >= 0.36) sEnd = bestIdx;
      }

      if (sStart >= 0 && sEnd >= sStart && (sStart > 0 || sEnd < enSents.length - 1)) {
        let { tStart, tEnd } = mapRefWindowToTarget(enSents, sStart, sEnd);
        // When English did NOT match literally (`!sStartLiteral` / `!sEndLiteral`, e.g. older English translation in base draft),
        // an exact literal Chinese sentence hit (`zIdx`) is authoritative and MUST replace the fuzzy English guess (fixes French #04 `[…]` over-extraction)!
        if ((!sStartLiteral || !sEndLiteral) && zhSents.length >= 2 && normDocZh.length >= 6) {
          if (!sStartLiteral) {
            const zhp = normDocZh.slice(0, Math.min(10, normDocZh.length));
            const zIdx = zhSents.findIndex((zs) => normMatchKey(zs).includes(zhp));
            if (zIdx >= 0) {
              tStart = mapRefWindowToTarget(zhSents, zIdx, zhSents.length - 1).tStart;
            }
          }
          if (!sEndLiteral) {
            const ztp = normDocZh.slice(-Math.min(10, normDocZh.length));
            for (let zIdx = zhSents.length - 1; zIdx >= 0; zIdx -= 1) {
              if (normMatchKey(zhSents[zIdx]).includes(ztp)) {
                tEnd = Math.max(tStart, mapRefWindowToTarget(zhSents, 0, zIdx).tEnd);
                break;
              }
            }
          }
          if (tEnd < tStart) tEnd = tStart;
        }
        const slicedTgt = tgtSents.slice(tStart, tEnd + 1).join(tgtSentJoiner).trim();
        const slicedEn = enSents.slice(sStart, sEnd + 1).join(" ").trim();
        if (slicedTgt.length >= 12) {
          workingTgt = slicedTgt;
          workingEn = slicedEn;
          if (zhSents.length >= 2) {
            let zS = -1;
            let zE = -1;
            if (normDocZh.length >= 6) {
              const zhp = normDocZh.slice(0, Math.min(10, normDocZh.length));
              const ztp = normDocZh.slice(-Math.min(10, normDocZh.length));
              for (let zi = 0; zi < zhSents.length; zi += 1) {
                const curLen = normMatchKey(zhSents[zi]).length;
                const win = normMatchKey(zhSents.slice(zi, zi + 3).join(""));
                const pos = win.indexOf(zhp);
                if (pos >= 0 && pos < Math.max(1, curLen)) {
                  zS = zi;
                  break;
                }
              }
              for (let zi = zhSents.length - 1; zi >= Math.max(0, zS); zi -= 1) {
                const prevLen = normMatchKey(zhSents.slice(Math.max(0, zi - 2), zi).join("")).length;
                const win = normMatchKey(zhSents.slice(Math.max(0, zi - 2), zi + 1).join(""));
                const lastPos = win.lastIndexOf(ztp);
                if (lastPos >= 0 && lastPos + ztp.length > prevLen) {
                  zE = zi;
                  break;
                }
              }
            }
            if (zS < 0 && qZhSents.length > 0) {
              let topSim = 0;
              zhSents.forEach((zs, zi) => {
                const sim = similarityScore(qZhSents[0], zs);
                if (sim > topSim) {
                  topSim = sim;
                  if (sim >= 0.36) zS = zi;
                }
              });
            }
            if (zE < 0 && qZhSents.length > 0) {
              let topSim = 0;
              for (let zi = Math.max(0, zS); zi < zhSents.length; zi += 1) {
                const sim = similarityScore(qZhSents[qZhSents.length - 1], zhSents[zi]);
                if (sim > topSim) {
                  topSim = sim;
                  if (sim >= 0.36) zE = zi;
                }
              }
            }
            if (zS < 0) zS = Math.min(zhSents.length - 1, Math.round((sStart / enSents.length) * zhSents.length));
            if (zE < zS) {
              zE = Math.max(zS, Math.min(zhSents.length - 1, Math.round(((sEnd + 1) / enSents.length) * zhSents.length) - 1));
            }
            workingZh = zhSents.slice(zS, zE + 1).join("");
          }
          slicedByEn = true;
        }
      }
    }

    // Parallel Chinese sentence-window alignment (for 2-column ZH+Target Google Docs OR when English probes/fuzzy missed)
    if (!slicedByEn && zhSents.length >= 2 && normDocZh.length >= 6 && normLibZh.length > normDocZh.length) {
      const zhHeadProbes = [
        normDocZh.slice(0, Math.min(12, normDocZh.length)),
        normDocZh.length >= 20 ? normDocZh.slice(6, 18) : "",
        normDocZh.slice(0, Math.min(6, normDocZh.length)),
      ].filter((p) => p.length >= 4);
      const zhTailProbes = [
        normDocZh.slice(-Math.min(12, normDocZh.length)),
        normDocZh.length >= 20 ? normDocZh.slice(-18, -6) : "",
        normDocZh.slice(-Math.min(6, normDocZh.length)),
      ].filter((p) => p.length >= 4);

      let zStart = -1;
      for (const zp of zhHeadProbes) {
        for (let idx = 0; idx < zhSents.length; idx += 1) {
          const curLen = normMatchKey(zhSents[idx]).length;
          const win = normMatchKey(zhSents.slice(idx, idx + 3).join(""));
          const pos = win.indexOf(zp);
          if (pos >= 0 && pos < Math.max(1, curLen)) {
            zStart = idx;
            break;
          }
        }
        if (zStart >= 0) break;
      }
      if (zStart < 0 && qZhSents.length > 0) {
        let bestIdx = -1;
        let bestSim = 0;
        for (let idx = 0; idx < zhSents.length; idx += 1) {
          const sim = similarityScore(qZhSents[0], zhSents[idx]);
          if (sim > bestSim) {
            bestSim = sim;
            bestIdx = idx;
          }
        }
        if (bestSim >= 0.42) zStart = bestIdx;
      }

      let zEnd = -1;
      for (const zp of zhTailProbes) {
        for (let idx = zhSents.length - 1; idx >= Math.max(0, zStart); idx -= 1) {
          const prevLen = normMatchKey(zhSents.slice(Math.max(0, idx - 2), idx).join("")).length;
          const win = normMatchKey(zhSents.slice(Math.max(0, idx - 2), idx + 1).join(""));
          const lastPos = win.lastIndexOf(zp);
          if (lastPos >= 0 && lastPos + zp.length > prevLen) {
            zEnd = idx;
            break;
          }
        }
        if (zEnd >= 0) break;
      }
      if (zEnd < 0 && qZhSents.length > 0) {
        let bestIdx = -1;
        let bestSim = 0;
        for (let idx = Math.max(0, zStart); idx < zhSents.length; idx += 1) {
          const sim = similarityScore(qZhSents[qZhSents.length - 1], zhSents[idx]);
          if (sim > bestSim) {
            bestSim = sim;
            bestIdx = idx;
          }
        }
        if (bestSim >= 0.42) zEnd = bestIdx;
      }

      if (zStart >= 0 && zEnd >= zStart && (zStart > 0 || zEnd < zhSents.length - 1)) {
        const { tStart, tEnd } = mapRefWindowToTarget(zhSents, zStart, zEnd);
        const slicedTgt = tgtSents.slice(tStart, tEnd + 1).join(tgtSentJoiner).trim();
        if (slicedTgt.length >= 12) {
          workingTgt = slicedTgt;
          workingZh = zhSents.slice(zStart, zEnd + 1).join("");
        }
      }
    }
  }

  const fullSentenceTarget = workingTgt;
  const fullSentenceEn = workingEn;

  // Step B: Leading clause / conjunction head-crop within the first kept sentence
  // (e.g. "In addition, in the period..." -> "In the period..."; "Ah, you should..." -> "You should...";
  // "So, Satan uses..." -> "Satan uses..."; "There is another point to add: The matter..." -> "The matter...")
  const wNormEn = normMatchKey(workingEn);
  const wNormZh = normMatchKey(workingZh);
  const headProbeEn = normDocEn.slice(0, Math.min(14, normDocEn.length));
  const enHeadPos = headProbeEn.length >= 8 ? wNormEn.indexOf(headProbeEn) : -1;
  const cleanQEn = stripOuterDoubleQuotes(searchEn).trim();
  const lowWorkEn = workingEn.toLowerCase();
  const noHeadCropInSource =
    (headProbeEn.length >= 8 && wNormEn.startsWith(headProbeEn)) ||
    (cleanQEn.length >= 10 && lowWorkEn.startsWith(cleanQEn.slice(0, 10).toLowerCase())) ||
    (normDocZh.length >= 4 && wNormZh.startsWith(normDocZh.slice(0, Math.min(6, normDocZh.length))));
  let rawEnPos = -1;
  if (!noHeadCropInSource) {
    for (const plen of [24, 16, 10]) {
      if (cleanQEn.length >= plen) {
        const p = lowWorkEn.indexOf(cleanQEn.slice(0, plen).toLowerCase());
        if (p > 0 && !/[.!?][”"»“'’)]?\s+$/.test(workingEn.slice(0, p))) {
          rawEnPos = p;
          break;
        }
      }
    }
  }
  let droppedZhPrefix = "";
  if (!noHeadCropInSource) {
    for (const [zStartOff, zlen] of [
      [0, 8],
      [0, 5],
      [0, 3],
      [1, 4],
    ] as const) {
      if (searchZh.length >= zStartOff + zlen) {
        const zp = workingZh.indexOf(searchZh.slice(zStartOff, zStartOff + zlen));
        if (zp > zStartOff) {
          const candPre = workingZh.slice(0, zp - zStartOff);
          if (!/[。！？!?]/.test(candPre)) {
            droppedZhPrefix = candPre;
            break;
          }
        }
      }
    }
  }
  // Guard against false mid-sentence chop when updated canonical English inverted clause order
  // (e.g. "Regardless of whether..., parents should not..." vs old draft "parents should not..., whether...")
  // while Chinese confirms the quote begins right at the start of the sentence (after at most a short connective)!
  const zhStartsAtSentenceHead = Boolean(
    workingZh &&
      searchZh.length >= 6 &&
      droppedZhPrefix.length <= 10 &&
      (workingZh.indexOf(searchZh.slice(0, Math.min(6, searchZh.length))) >= 0 &&
        workingZh.indexOf(searchZh.slice(0, Math.min(6, searchZh.length))) <= 10),
  );
  let droppedEnPrefix =
    rawEnPos > 0 &&
    !(zhStartsAtSentenceHead && rawEnPos > 36) &&
    !/[.!?][”"»“'’)]?\s+$/.test(workingEn.slice(0, rawEnPos))
      ? workingEn.slice(0, rawEnPos)
      : "";
  if (!droppedEnPrefix && zhStartsAtSentenceHead && rawEnPos > 36) {
    rawEnPos = -1;
  }

  if (droppedEnPrefix || droppedZhPrefix || (enHeadPos > 0 && enHeadPos <= 90 && !/[.!?]/.test(workingEn.slice(0, enHeadPos)))) {
    const capRef = cleanQEn || "A";
    const enBoundaryCount = (droppedEnPrefix.match(/[,;—–:]/g) ?? []).length;
    const zhBoundaryCount = (droppedZhPrefix.match(/[，,；;—–：:]/g) ?? []).length;
    const isMultiClauseMidSentenceHead =
      (droppedEnPrefix.length > 48 && enBoundaryCount >= 2) ||
      (droppedZhPrefix.length > 18 && zhBoundaryCount >= 2);

    const hasDroppedColon = !isMultiClauseMidSentenceHead && (droppedEnPrefix.includes(":") || droppedZhPrefix.includes("："));
    const hasDroppedCommaOrIntro =
      !isMultiClauseMidSentenceHead &&
      (/^[^.!?\n]{1,85}[,，]\s*(?:and\s+that\s+is\s+that\s+)?$/iu.test(droppedEnPrefix) ||
        (droppedZhPrefix.length > 0 && droppedZhPrefix.length <= 24));

    if (isMultiClauseMidSentenceHead) {
      const tgtHeadSents = splitSents(workingTgt);
      const enHeadSents = splitSents(workingEn);
      const zhHeadSents = splitZhSents(workingZh);
      const firstTgtSent = tgtHeadSents[0] ?? workingTgt;
      const suffixTgtAfterFirst = tgtHeadSents.length > 1 ? ` ${tgtHeadSents.slice(1).join(" ").trim()}` : "";
      const firstEnSent = enHeadSents[0] ?? workingEn;
      const firstZhSent = zhHeadSents[0] ?? workingZh;

      const headRatio =
        rawEnPos > 0 && firstEnSent.length > rawEnPos
          ? rawEnPos / firstEnSent.length
          : droppedZhPrefix.length > 0 && firstZhSent.length > droppedZhPrefix.length
            ? droppedZhPrefix.length / firstZhSent.length
            : -1;
      const refBoundaryCount = rawEnPos > 0 ? enBoundaryCount : zhBoundaryCount;
      const enSemiCount = (droppedEnPrefix.match(/[;；]/g) ?? []).length;
      const cutAtSemicolonInEn = /[;；]\s*$/.test(droppedEnPrefix);

      if (headRatio > 0.03 && headRatio < 0.96) {
        let bestCut = -1;
        let bestScore = Infinity;
        let seenBoundaries = 0;
        let seenSemis = 0;
        let parenDepth = 0;
        for (let ti = 0; ti < firstTgtSent.length; ti += 1) {
          const ch = firstTgtSent[ti];
          if (ch === "(" || ch === "（") parenDepth += 1;
          else if ((ch === ")" || ch === "）") && parenDepth > 0) parenDepth -= 1;
          else if (parenDepth === 0 && /[,，;；—–:]/.test(ch) && ti >= 8 && ti <= firstTgtSent.length - 10) {
            seenBoundaries += 1;
            const isSemi = ch === ";" || ch === "；";
            if (isSemi) seenSemis += 1;
            const r = (ti + 1) / firstTgtSent.length;
            if (Math.abs(r - headRatio) <= 0.26) {
              const idxBonus = refBoundaryCount > 0 && seenBoundaries === refBoundaryCount ? -0.03 : 0;
              const semiKindBonus = cutAtSemicolonInEn && isSemi ? -0.045 : 0;
              const semiIdxBonus = cutAtSemicolonInEn && isSemi && enSemiCount > 0 && seenSemis === enSemiCount ? -0.04 : 0;
              const dist = Math.abs(r - headRatio) + idxBonus + semiKindBonus + semiIdxBonus;
              if (dist < bestScore) {
                bestScore = dist;
                bestCut = ti;
              }
            }
          }
        }
        if (bestCut >= 8) {
          const slicedHead = firstTgtSent.slice(bestCut + 1).trim();
          if (slicedHead.length >= 10) {
            workingTgt = `${capitalizeLeadingLetterIfNeeded(slicedHead, capRef)}${suffixTgtAfterFirst}`.trim();
          }
        }
      }
    } else if (hasDroppedColon) {
      const mColon = /^[^.!?;；\n]{2,120}?[:：]\s*([\s\S]+)$/u.exec(workingTgt);
      const mCommaFallback = /^[^,，.!?:：;；\n]{1,42}[,，]\s*([\s\S]+)$/u.exec(workingTgt);
      if (mColon && mColon[1].trim().length >= 12) {
        workingTgt = capitalizeLeadingLetterIfNeeded(mColon[1].trim(), capRef);
      } else if (mCommaFallback && mCommaFallback[1].trim().length >= 12) {
        workingTgt = capitalizeLeadingLetterIfNeeded(mCommaFallback[1].trim(), capRef);
      }
    } else if (hasDroppedCommaOrIntro) {
      const mComma = /^[^,，.!?:：;；\n]{1,36}[,，]\s*([\s\S]+)$/u.exec(workingTgt);
      const mColonAlt =
        droppedEnPrefix.length >= 18 || droppedZhPrefix.length >= 6
          ? /^[^.!?;；\n]{3,110}?[:：]\s*([\s\S]+)$/u.exec(workingTgt)
          : null;
      if (mComma && mComma[1].trim().length >= 12 && droppedEnPrefix.length <= 42) {
        workingTgt = capitalizeLeadingLetterIfNeeded(mComma[1].trim(), capRef);
      } else if (mColonAlt && mColonAlt[1].trim().length >= 12) {
        workingTgt = capitalizeLeadingLetterIfNeeded(mColonAlt[1].trim(), capRef);
      } else if (mComma && mComma[1].trim().length >= 12) {
        workingTgt = capitalizeLeadingLetterIfNeeded(mComma[1].trim(), capRef);
      }
    }
    if (droppedEnPrefix && rawEnPos > 0) {
      workingEn = capitalizeLeadingLetterIfNeeded(workingEn.slice(rawEnPos).trim(), capRef);
    } else if (droppedZhPrefix && workingEn) {
      const mEnConn = /^[^,，.!?:：;；\n]{1,36},\s*([\s\S]{12,})$/u.exec(workingEn);
      if (mEnConn) workingEn = capitalizeLeadingLetterIfNeeded(mEnConn[1].trim(), capRef);
    }
    if (droppedZhPrefix && workingZh.startsWith(droppedZhPrefix)) {
      workingZh = workingZh.slice(droppedZhPrefix.length).trim();
    }
  }

  let deletedTargetPrefix = "";
  if (workingTgt !== fullSentenceTarget) {
    // Compute exact prefix removed from `fullSentenceTarget` (matching case-insensitively across capitalized first char)
    const restProbe = workingTgt.slice(1, Math.min(18, workingTgt.length));
    const idxRest = restProbe.length >= 4 ? fullSentenceTarget.indexOf(restProbe) : -1;
    if (idxRest > 1) {
      deletedTargetPrefix = fullSentenceTarget.slice(0, idxRest - 1);
    }
  }
  const postStepBTgt = workingTgt;
  const postStepBEn = workingEn;
  const postStepBZh = workingZh;

  // Step C: Intra-sentence trailing clause crop within the FINAL sentence only
  // (e.g. Sample 67 R5 Slot 0: "...lifelong regret" cropped before ", just as Moses...")
  const cleanQEnTail = cleanQEn.replace(/[.。!！?？]+$/, "").trim();
  const cleanQZhTail = stripOuterDoubleQuotes(searchZh).replace(/[.。!！?？]+$/, "").trim();
  const postStepBEnNorm = normMatchKey(workingEn);
  const enStillHasExtraClause = normDocEn.length >= 10 && postStepBEnNorm.length > normDocEn.length * 1.22;
  const zhOnlyStillHasExtraClause = normDocEn.length < 10 && cleanQZhTail.length >= 6 && normLibZh.length > normDocZh.length * 1.22;

  if (enStillHasExtraClause || zhOnlyStillHasExtraClause) {
    const tgtFinalSents = splitSents(workingTgt);
    const enFinalSents = splitSents(workingEn);
    const lastTgtSent = tgtFinalSents[tgtFinalSents.length - 1] ?? workingTgt;
    const prefixTgtBeforeLast =
      tgtFinalSents.length > 1 ? `${tgtFinalSents.slice(0, -1).join(" ").trim()} ` : "";
    const lastEnSent = enFinalSents[enFinalSents.length - 1] ?? workingEn;

    let tailRatio = -1;
    let refBoundaryCount = -1;
    let refSemiCount = -1;
    let cutAtSemicolon = false;
    let exactEnEndIdx = -1;
    const lowLastEn = lastEnSent.toLowerCase();
    const cleanQEnNoSemi = cleanQEnTail.replace(/[;；,，]\s*$/, "").trim();

    for (const tlen of [28, 20, 14]) {
      if (cleanQEnNoSemi.length >= tlen) {
        const probe = cleanQEnNoSemi.slice(-tlen).toLowerCase();
        const pos = lowLastEn.indexOf(probe);
        if (pos >= 0) {
          const endIdx = pos + probe.length;
          if (endIdx < lastEnSent.length - 12 && /^\s*[,;—–:]/.test(lastEnSent.slice(endIdx))) {
            exactEnEndIdx = endIdx;
            tailRatio = endIdx / lastEnSent.length;
            refBoundaryCount = (lastEnSent.slice(0, endIdx).match(/[,;—–]/g) ?? []).length;
            const nextDelim = /^\s*([,;—–:])/.exec(lastEnSent.slice(endIdx))?.[1] ?? "";
            cutAtSemicolon = nextDelim === ";";
            if (cutAtSemicolon) {
              refSemiCount = (lastEnSent.slice(0, endIdx).match(/;/g) ?? []).length + 1;
            }
            break;
          }
        }
      }
    }

    // Semicolon-clause fuzzy fallback when old English draft wording was revised (e.g. "must also live" -> "will also go through")
    if (tailRatio < 0 && cleanQEnNoSemi.length >= 16 && lastEnSent.includes(";")) {
      const enSemiClauses = lastEnSent.split(";");
      const qSemiCount = (cleanQEnNoSemi.match(/;/g) ?? []).length;
      if (enSemiClauses.length > qSemiCount + 1) {
        const candPrefix = enSemiClauses.slice(0, qSemiCount + 1).join(";");
        if (similarityScore(cleanQEnNoSemi, candPrefix) >= 0.48) {
          exactEnEndIdx = candPrefix.length;
          tailRatio = exactEnEndIdx / lastEnSent.length;
          refBoundaryCount = (candPrefix.match(/[,;—–]/g) ?? []).length;
          cutAtSemicolon = true;
          refSemiCount = qSemiCount + 1;
        }
      }
    }

    let exactZhCutPos = -1;
    let hostZhForCut = "";
    if (cleanQZhTail.length >= 6 && workingZh) {
      const zhCandSents = workingZh.split(/(?<=[。！？!?])\s*/u).filter(Boolean);
      const cleanZhNoPunct = cleanQZhTail.replace(/[，,；;：:]\s*$/, "");
      for (const zlen of [24, 18, 12, 8, 6]) {
        if (cleanZhNoPunct.length < zlen) continue;
        const zProbe = cleanZhNoPunct.slice(-zlen);
        const host = zhCandSents.find((zs) => zs.includes(zProbe));
        if (host) {
          const zpos = host.indexOf(zProbe);
          const zEnd = zpos + zProbe.length;
          if (zpos >= 0 && zEnd < host.length - 4 && /^[，,；;—–：:]/.test(host.slice(zEnd))) {
            hostZhForCut = host;
            exactZhCutPos = zEnd;
            if (tailRatio < 0) {
              tailRatio = zEnd / host.length;
              refBoundaryCount = (host.slice(0, zEnd).match(/[，,；;—–]/g) ?? []).length;
              if (/^[；;]/.test(host.slice(zEnd))) cutAtSemicolon = true;
            }
            break;
          }
        }
      }
    }

    if (tailRatio > 0.03 && tailRatio < 0.96) {
      let bestCut = -1;
      let bestScore = Infinity;
      let seenBoundaries = 0;
      let seenSemis = 0;
      let parenDepth = 0;
      for (let ti = 0; ti < lastTgtSent.length; ti += 1) {
        const ch = lastTgtSent[ti];
        if (ch === "(" || ch === "（") parenDepth += 1;
        else if ((ch === ")" || ch === "）") && parenDepth > 0) parenDepth -= 1;
        else if (parenDepth === 0 && /[,，;；—–]/.test(ch) && ti >= 10 && ti <= lastTgtSent.length - 10) {
          const isSemi = ch === ";" || ch === "；";
          if (isSemi) seenSemis += 1;
          const r = ti / lastTgtSent.length;
          if (Math.abs(r - tailRatio) <= 0.24) {
            const idxBonus = refBoundaryCount >= 0 && seenBoundaries === refBoundaryCount ? -0.03 : 0;
            const semiKindBonus = cutAtSemicolon && isSemi ? -0.045 : 0;
            const semiIdxBonus = cutAtSemicolon && isSemi && refSemiCount > 0 && seenSemis === refSemiCount ? -0.04 : 0;
            const dist = Math.abs(r - tailRatio) + idxBonus + semiKindBonus + semiIdxBonus;
            if (dist < bestScore) {
              bestScore = dist;
              bestCut = ti;
            }
          }
          seenBoundaries += 1;
        }
      }
      if (bestCut > 10) {
        const keepSemi = opts?.isBeforeEllipsis && lastTgtSent[bestCut] === ";";
        workingTgt = `${prefixTgtBeforeLast}${lastTgtSent.slice(0, keepSemi ? bestCut + 1 : bestCut).trim()}`.trim();
      }
      if (exactEnEndIdx > 0 && exactEnEndIdx < lastEnSent.length - 8) {
        const keepEnSemi = opts?.isBeforeEllipsis && lastEnSent[exactEnEndIdx] === ";";
        const preEn = enFinalSents.length > 1 ? `${enFinalSents.slice(0, -1).join(" ").trim()} ` : "";
        workingEn = `${preEn}${lastEnSent.slice(0, keepEnSemi ? exactEnEndIdx + 1 : exactEnEndIdx).trim()}`.trim();
      }
      if (exactZhCutPos > 0 && hostZhForCut && workingZh.includes(hostZhForCut)) {
        const hPos = workingZh.indexOf(hostZhForCut);
        const absEnd = hPos + exactZhCutPos;
        const nextCh = workingZh[absEnd] ?? "";
        const keepZhComma = opts?.isBeforeEllipsis && /[，,；;]/.test(nextCh) && /[，,；;]\s*$/.test(searchZh.trim());
        workingZh = workingZh.slice(0, absEnd + (keepZhComma ? 1 : 0)).trim();
      }
    }
  }

  let deletedTargetSuffix = "";
  if (workingTgt !== postStepBTgt && postStepBTgt.startsWith(workingTgt.slice(0, Math.min(20, workingTgt.length)))) {
    deletedTargetSuffix = postStepBTgt.slice(workingTgt.length);
  }
  const deletedEnSuffix =
    workingEn !== postStepBEn && postStepBEn.startsWith(workingEn.slice(0, Math.min(20, workingEn.length)))
      ? postStepBEn.slice(workingEn.length)
      : "";
  const deletedZhSuffix =
    workingZh !== postStepBZh && postStepBZh.startsWith(workingZh.slice(0, Math.min(12, workingZh.length)))
      ? postStepBZh.slice(workingZh.length)
      : "";

  const truncationDetail: QuoteTruncationDetail = {
    hasHeadCrop: Boolean(deletedTargetPrefix || droppedEnPrefix || droppedZhPrefix),
    hasTailCrop: Boolean(deletedTargetSuffix || deletedEnSuffix || deletedZhSuffix),
    hasMidEllipsis: false,
    fullSentenceTarget,
    croppedTarget: workingTgt,
    deletedTargetPrefix,
    deletedTargetSuffix,
    fullSentenceEn,
    deletedEnPrefix: droppedEnPrefix,
    deletedEnSuffix,
    deletedZhPrefix: droppedZhPrefix,
    deletedZhSuffix,
  };

  if (opts?.fullSentenceOnly) {
    return {
      target: fullSentenceTarget,
      chinese: workingZh,
      english: fullSentenceEn,
      truncationDetail,
    };
  }

  return { target: workingTgt, chinese: workingZh, english: workingEn, truncationDetail };
}

export interface GodWordsLookupResult {
  found: boolean;
  targetText: string;
  chineseText?: string;
  englishText?: string;
  isTruncatedOrModified: boolean;
  truncationDetail?: QuoteTruncationDetail;
  note: string;
  comment?: string;
}

export function lookupGodWordsInCatalog(
  zh: string,
  en: string,
  catalog: LanguageCatalog,
  rule: PunctuationRule,
  specialProfiles: LanguageSpecialRuleProfile[] = [],
  citationHint?: string,
  internalOpts?: { isBeforeEllipsis?: boolean; fullSentenceOnly?: boolean },
): GodWordsLookupResult {
  const specialProfile = resolveSpecialRuleProfile(rule.langCode, specialProfiles);
  const forbidHalfSentenceChop = Boolean(specialProfile.forbidAutoTruncate);
  const effectiveOpts =
    forbidHalfSentenceChop && !internalOpts?.fullSentenceOnly
      ? { ...(internalOpts ?? {}), fullSentenceOnly: true }
      : internalOpts;

  const cleanZh = zh.replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, "").trim();
  const cleanEn = en.replace(/^(?:Almighty God says|God says|The Lord Jesus says):\s*/i, "").trim();
  const hasEllipsis = /(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)/.test(`${cleanZh} ${cleanEn}`);

  const searchZh = stripOuterDoubleQuotes(cleanZh);
  const searchEn = stripOuterDoubleQuotes(cleanEn);

  const resolveCanonicalZhEnForSinglePart = (): { chinese?: string; english?: string } => {
    if (catalog.articleDocsCache.size === 0) return {};
    const hEntry = citationHint ? findArticleInCatalog(catalog.articles, citationHint) : null;
    const hUrls = new Set<string>(hEntry ? [hEntry.docUrl, ...(hEntry.childDocUrls ?? [])].filter(Boolean) : []);
    const ordered = [
      ...[...catalog.articleDocsCache.entries()].filter(([u]) => hUrls.has(u)),
      ...[...catalog.articleDocsCache.entries()].filter(([u]) => !hUrls.has(u)),
    ];
    let topCov = -1;
    let topPara: ArticleParagraph | null = null;
    for (const [, paras] of ordered) {
      const hit = matchBestParagraphSpan(paras, searchZh, searchEn);
      if (hit && hit.paragraph.target.trim() && hit.coverage > topCov) {
        topCov = hit.coverage;
        topPara = hit.paragraph;
        if (topCov >= 0.999) break;
      }
    }
    if (!topPara) return {};
    const cropped3 = cropTrilingualParagraphToQuoteBoundaries(
      topPara.target,
      topPara.english,
      topPara.chinese,
      searchEn,
      searchZh,
      effectiveOpts,
    );
    return {
      ...(cropped3.chinese ? { chinese: cropped3.chinese } : {}),
      ...(cropped3.english ? { english: cropped3.english } : {}),
    };
  };

  // 0. Check Gemini AI verbatim-verified excerpt cache first (100% substring-verified against canonical .DOCX + length-ratio guarded)
  // Note: When `effectiveOpts?.fullSentenceOnly` is true (Tab 4 摘神话 or German `forbidAutoTruncate`), skip pre-cropped AI snippet so full complete sentence + truncationDetail are computed!
  if (!effectiveOpts?.fullSentenceOnly && catalog.aiVerifiedExcerpts && catalog.aiVerifiedExcerpts.size > 0) {
    const kZh = normMatchKey(searchZh);
    const kEn = normMatchKey(searchEn);
    const aiHit =
      (kZh ? catalog.aiVerifiedExcerpts.get(kZh) : undefined) ??
      (kEn ? catalog.aiVerifiedExcerpts.get(kEn) : undefined);
    const qEnCleanLen = searchEn.trim().length;
    const isCompactTgt = /^(?:zh|ja|ko|th|my|km|lo)/i.test(rule.langCode);
    const minEnRatio = qEnCleanLen >= 80 ? 0.68 : 0.5;
    const aiLenOk =
      Boolean(aiHit?.targetText) &&
      (qEnCleanLen < 40 ||
        isCompactTgt ||
        (aiHit!.targetText.length >= qEnCleanLen * minEnRatio && aiHit!.targetText.length <= qEnCleanLen * 2.45));
    if (aiHit && aiHit.targetText && aiLenOk) {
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
      const canonZhEn = !hasEllipsis ? resolveCanonicalZhEnForSinglePart() : {};
      return {
        found: true,
        targetText: cleanedTarget,
        ...(canonZhEn.chinese ? { chineseText: canonZhEn.chinese } : {}),
        ...(canonZhEn.english ? { englishText: canonZhEn.english } : {}),
        isTruncatedOrModified: aiHit.hasEllipsisOrMod,
        note: aiHit.correctionDetail
          ? `${aiHit.correctionDetail}`
          : "已通过 Gemini AI 从单篇原文精准对齐摘取（100% 原文逐字核验）",
        ...(modComment ? { comment: modComment } : {}),
      };
    }
  }

  // 0b. Multi-part lookup when explicit mid-quote ellipsis (…… / ...) is present without leading ellipsis
  if (hasEllipsis && !/^(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)/.test(searchZh.trim())) {
    const zhParts = searchZh
      .split(/\s*(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)\s*/u)
      .map((s) => s.trim())
      .filter(Boolean);
    const enParts = searchEn
      .split(/\s*(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)\s*/u)
      .map((s) => s.trim())
      .filter(Boolean);
    if (zhParts.length >= 2) {
      const subTargets: string[] = [];
      const subZhs: string[] = [];
      const subEns: string[] = [];
      let allSubFound = true;
      const extSpkPrefixes = [
        catalog.godSaysText?.trim(),
        catalog.commonFixedTerms.get("神说：")?.trim(),
        catalog.commonFixedTerms.get("主耶稣说：")?.trim(),
      ].filter((x): x is string => Boolean(x));

      const subDetails: QuoteTruncationDetail[] = [];
      for (let pi = 0; pi < zhParts.length; pi += 1) {
        const isBeforeEll = pi < zhParts.length - 1;
        // Preserve trailing comma in zhParts[pi] if original searchZh had `，……` right after it!
        const rawPartZh =
          isBeforeEll && !/[。！？!?，,；;]$/.test(zhParts[pi]) && searchZh.includes(`${zhParts[pi]}，`)
            ? `${zhParts[pi]}，`
            : zhParts[pi];
        const subRes = lookupGodWordsInCatalog(
          rawPartZh,
          enParts[pi] ?? "",
          catalog,
          rule,
          specialProfiles,
          citationHint,
          { isBeforeEllipsis: isBeforeEll, fullSentenceOnly: effectiveOpts?.fullSentenceOnly },
        );
        if (!subRes.found || !subRes.targetText) {
          allSubFound = false;
          break;
        }
        if (subRes.truncationDetail) {
          subDetails.push(subRes.truncationDetail);
        }
        let subRaw = subRes.targetText.replace(/\[[a-z]\]/g, "").trim();
        for (const sp of extSpkPrefixes) {
          if (subRaw.startsWith(sp)) {
            subRaw = subRaw.slice(sp.length).trim();
            break;
          }
        }
        const stripped = stripOuterDoubleQuotes(subRaw).trim();
        subTargets.push(stripped);
        subZhs.push((subRes.chineseText || rawPartZh).trim());
        subEns.push((subRes.englishText || enParts[pi] || "").trim());
      }
      if (allSubFound && subTargets.length === zhParts.length) {
        const ell = rule.ellipsis || "...";
        const joiner = NO_SPACE_LANGS.has(rule.langCode) ? ell : ` ${ell} `;
        const joined = subTargets.join(joiner).replace(/\s{2,}/g, " ");
        const joinedZh = subZhs.join("……");
        const joinedEn = subEns.every(Boolean) ? subEns.join(" … ").replace(/\s{2,}/g, " ") : undefined;
        const firstD = subDetails[0];
        const lastD = subDetails[subDetails.length - 1];
        const combinedTruncDetail: QuoteTruncationDetail = {
          hasHeadCrop: subDetails.some((d) => d.hasHeadCrop),
          hasTailCrop: subDetails.some((d) => d.hasTailCrop),
          hasMidEllipsis: true,
          fullSentenceTarget: joined,
          croppedTarget: subDetails.length > 0 ? subDetails.map((d) => d.croppedTarget).join(joiner) : joined,
          deletedTargetPrefix: firstD?.deletedTargetPrefix || "",
          deletedTargetSuffix: lastD?.deletedTargetSuffix || "",
          fullSentenceEn: joinedEn || searchEn,
          deletedEnPrefix: firstD?.deletedEnPrefix || "",
          deletedEnSuffix: lastD?.deletedEnSuffix || "",
          deletedZhPrefix: firstD?.deletedZhPrefix || "",
          deletedZhSuffix: lastD?.deletedZhSuffix || "",
        };
        return {
          found: true,
          targetText: applyLanguageSpecialCleanup(joined, rule.langCode, { isGodWords: true }),
          ...(joinedZh ? { chineseText: joinedZh } : {}),
          ...(joinedEn ? { englishText: joinedEn } : {}),
          isTruncatedOrModified: true,
          truncationDetail: combinedTruncDetail,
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
        const r1 = lookupGodWordsInCatalog(p1Zh, p1En, catalog, rule, specialProfiles, citationHint);
        const r2 = lookupGodWordsInCatalog(p2Zh, p2En, catalog, rule, specialProfiles, citationHint);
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
  let bestZh = "";
  let bestIsPartial = false;
  let fromFellowship = false;

  // 1. Primary: single-article manuscripts (单篇优先; score ALL hinted docs first and pick highest shingle coverage!)
  const hintedEntry = citationHint ? findArticleInCatalog(catalog.articles, citationHint) : null;
  const hintedUrlSet = new Set<string>(
    hintedEntry ? [hintedEntry.docUrl, ...(hintedEntry.childDocUrls ?? [])].filter(Boolean) : [],
  );
  const hintedEntries = [...catalog.articleDocsCache.entries()].filter(([u]) => hintedUrlSet.has(u));
  const otherEntries = [...catalog.articleDocsCache.entries()].filter(([u]) => !hintedUrlSet.has(u));

  const pickBestAcrossEntries = (entries: Array<[string, ArticleParagraph[]]>) => {
    let topCov = -1;
    let topUrl = "";
    let topPara: ArticleParagraph | null = null;
    for (const [articleUrl, paras] of entries) {
      const hit = matchBestParagraphSpan(paras, searchZh, searchEn);
      if (hit && hit.paragraph.target.trim() && hit.coverage > topCov) {
        topCov = hit.coverage;
        topUrl = articleUrl;
        topPara = hit.paragraph;
        if (topCov >= 0.999) break;
      }
    }
    return topPara ? { articleUrl: topUrl, paragraph: topPara, coverage: topCov } : null;
  };

  const bestDocMatch = pickBestAcrossEntries(hintedEntries) ?? pickBestAcrossEntries(otherEntries);
  if (bestDocMatch) {
    const catEntry = catalog.articles.find(
      (a) => a.docUrl === bestDocMatch.articleUrl || a.childDocUrls?.includes(bestDocMatch.articleUrl),
    );
    bestTitle = catEntry?.zhTitle || bestDocMatch.articleUrl;
    bestTarget = bestDocMatch.paragraph.target.trim();
    bestEn = bestDocMatch.paragraph.english;
    bestZh = bestDocMatch.paragraph.chinese;
    bestIsPartial =
      normMatchKey(bestZh) !== normMatchKey(searchZh) ||
      (Boolean(bestEn) && normMatchKey(bestEn) !== normMatchKey(searchEn));
  } else {
    for (const [articleUrl, paras] of [...hintedEntries, ...otherEntries]) {
      const loc = locateParagraphInManuscript(paras, [probeRow]);
      if (loc && (loc.fullParagraphTarget || loc.matchedText)) {
        const catEntry = catalog.articles.find((a) => a.docUrl === articleUrl || a.childDocUrls?.includes(articleUrl));
        bestTitle = catEntry?.zhTitle || articleUrl;
        bestTarget = loc.fullParagraphTarget || loc.matchedText;
        bestEn = loc.rawFullParagraphEn || loc.fullParagraphEn;
        bestZh = loc.fullParagraphZh || "";
        bestIsPartial = loc.isPartial || loc.truncatedStart;
        break;
      }
    }
  }

  // 2. Fallback: G-column fellowship / scattered fragments cache (零散片段/神的交通)
  if (!bestTarget && catalog.fellowshipDocsCache) {
    for (const [docUrl, paras] of catalog.fellowshipDocsCache.entries()) {
      const hit = threePointProbeParagraphs(paras, searchZh, searchEn);
      if (hit && hit.target.trim()) {
        bestTitle = `零散片段/神的交通 (${docUrl})`;
        bestTarget = hit.target.trim();
        bestEn = hit.english;
        bestZh = hit.chinese;
        bestIsPartial =
          normMatchKey(hit.chinese) !== normMatchKey(searchZh) ||
          (Boolean(hit.english) && normMatchKey(hit.english) !== normMatchKey(searchEn));
        fromFellowship = true;
        break;
      }
      const loc = locateParagraphInManuscript(paras, [probeRow]);
      if (loc && (loc.matchedText || loc.fullParagraphTarget)) {
        bestTitle = `零散片段/神的交通 (${docUrl})`;
        bestTarget = loc.matchedText || loc.fullParagraphTarget;
        bestEn = loc.fullParagraphEn;
        bestIsPartial = loc.isPartial || loc.truncatedStart;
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
  const normDocZh = normMatchKey(searchZh);
  const normLibZh = normMatchKey(bestZh);
  const ratio = normLibEn ? normDocEn.length / normLibEn.length : 1;
  const hasBoundaryDiff =
    (normDocEn.length >= 10 && normLibEn.length > normDocEn.length && normLibEn !== normDocEn) ||
    (normDocZh.length >= 6 && normLibZh.length > normDocZh.length && normLibZh !== normDocZh);
  const looksTruncated = hasEllipsis || bestIsPartial || hasBoundaryDiff || (normDocEn.length > 15 && ratio < 0.82);

  if (looksTruncated) {
    const cropped3 = cropTrilingualParagraphToQuoteBoundaries(
      bestTarget,
      bestEn,
      bestZh,
      searchEn,
      searchZh,
      effectiveOpts,
    );
    const croppedFallback = cropped3.target;
    const td = cropped3.truncationDetail;
    const hadIntraSentCrop = Boolean(td?.hasHeadCrop || td?.hasTailCrop);

    const specialComments = collectLanguageSpecialComments(croppedFallback, rule.langCode, {
      isTruncated: true,
      isGodWords: true,
      customProfiles: specialProfiles,
    });
    const baseComment =
      forbidHalfSentenceChop && hadIntraSentCrop
        ? `【${rule.langName}保留整句不自动截取】此处中英存在半句截取，已保留单篇完整原句供人工核截${
            td?.deletedEnPrefix ? `（中英开头已截掉：${td.deletedEnPrefix.trim()}）` : ""
          }${td?.deletedEnSuffix ? `（中英结尾已截掉：${td.deletedEnSuffix.trim()}）` : ""}`
        : "此处涉及神话截取或主语调整，请结合中英底稿核对外文截取边界";
    return {
      found: true,
      targetText: applyLanguageSpecialCleanup(croppedFallback.replace(/\[[a-z]\]/g, ""), rule.langCode, { isGodWords: true }),
      ...(cropped3.chinese ? { chineseText: cropped3.chinese } : {}),
      ...(cropped3.english ? { englishText: cropped3.english } : {}),
      isTruncatedOrModified: Boolean(hasEllipsis || hadIntraSentCrop),
      ...(td
        ? {
            truncationDetail: {
              ...td,
              hasMidEllipsis: hasEllipsis,
            },
          }
        : {}),
      note:
        forbidHalfSentenceChop && hadIntraSentCrop
          ? `${rule.langName}禁止自动截半句：已保留单篇完整原句并添加截取批注`
          : `${fromFellowship ? "零散片段/神的交通：" : ""}检测到神话截取/改主语，已按中英底稿定位并标注批注提醒核对`,
      comment: [baseComment, ...specialComments].join("；"),
    };
  }

  let prefix = "";
  if (/^全能神说[：:]/.test(zh) || /^Almighty God says:/i.test(en)) {
    prefix = catalog.godSaysText || "Almighty God says:";
  } else if (/^神说[：:]/.test(zh) || /^God says:/i.test(en)) {
    prefix = catalog.commonFixedTerms.get("神说：") || catalog.godSaysText || "God says:";
  }
  if (prefix && rule.langCode === "ko") {
    prefix = prefix
      .replace(/전능하신\s*하나님이\s*말씀하셨다\.?$/, "전능하신 하나님께서 말씀하셨습니다.")
      .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\.?$/, "하나님께서 말씀하셨습니다.")
      .replace(/주\s*예수님이\s*말씀하셨다\.?$/, "주 예수님께서 말씀하셨습니다.");
  }

  const cleanedTarget = applyLanguageSpecialCleanup(bestTarget.replace(/\[[a-z]\]/g, ""), rule.langCode, { isGodWords: true });
  const formattedBody =
    formatQuotedBlockLines([stripOuterDoubleQuotes(cleanedTarget)], rule, true, true)[0] ?? cleanedTarget;
  const formatted = prefix ? `${prefix.trim()} ${formattedBody}`.trim() : formattedBody;

  const extraComments = collectLanguageSpecialComments(formatted, rule.langCode, {
    isGodWords: true,
    customProfiles: specialProfiles,
  });

  const fullCleanZh = bestZh.replace(/\[[a-z]\]/g, "").trim();
  const fullCleanEn = bestEn.replace(/\[[a-z]\]/g, "").trim();

  return {
    found: true,
    targetText: formatted,
    ...(fullCleanZh ? { chineseText: fullCleanZh } : {}),
    ...(fullCleanEn ? { englishText: fullCleanEn } : {}),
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

  const fallbackLocalizedRef = refHint ? localizeBibleCitationFallback(refHint, catalog.rule.langCode) : "";

  return {
    found: false,
    targetText: "",
    ...(fallbackLocalizedRef ? { targetCitationRef: fallbackLocalizedRef } : {}),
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
      .replace(/^(?:神话语诗歌|经历诗歌|诗歌|Hymn)\s*\d*\s*[:：\-—.]?\s*/i, "")
      .replace(/^\d+[\s.、．\-—]+/, "")
      .replace(/^[《“"«„]+|[》”"»“]+$/g, "")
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
    const authorIsBlue = isAuthor && Boolean(srcRow?.cells[1]?.hasBlue || srcRow?.cells[0]?.hasBlue);
    const isBlue =
      titleIsBlue ||
      authorIsBlue ||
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
    const defaultBodySz = typo.bodyHalfPt;
    const szHalfPt = isTitle
      ? typo.titleHalfPt
      : isAuthor
        ? typo.authorHalfPt
        : isCitation
          ? typo.citationHalfPt
          : defaultBodySz;

    const stripFirstLineIndentIfHeading = (xml: string | undefined): string | undefined => {
      if (!xml) return undefined;
      if (!isTitle && row.semantic !== "speaker_heading") return xml;
      return xml
        .replace(/<w:ind\b[^>]*\/>/g, "")
        .replace(/<w:ind\b[\s\S]*?<\/w:ind>/g, "");
    };

    const pPrSource = stripFirstLineIndentIfHeading(
      srcRow?.cells[2]?.firstPPrXml ??
        srcRow?.cells[1]?.firstPPrXml ??
        srcRow?.cells[0]?.firstPPrXml,
    );
    const upd: DocxRowUpdate = { rowIndex: row.rowIndex };
    let changed = false;

    if (row.chineseAfter !== undefined || (isTitle && /<w:ind\b/.test(srcRow?.cells[0]?.firstPPrXml ?? ""))) {
      const targetZhText = row.chineseAfter ?? srcRow?.cells[0]?.text ?? row.chinese;
      const zhRunsSource = row.chineseRuns ?? srcRow?.cells[0]?.paragraphs.flatMap((p) => p.runs);
      const zhRunsValid = Boolean(
        zhRunsSource &&
          zhRunsSource.length > 0 &&
          normMatchKey(zhRunsSource.map((r) => r.text).join("")) === normMatchKey(targetZhText),
      );
      upd.col0 = {
        ...(zhRunsValid ? { runs: zhRunsSource } : {}),
        text: targetZhText,
        isBlue,
        isBold: isTitle || row.semantic === "god_words" || row.semantic === "hymn_title" || row.semantic === "hymn_lyrics",
        szHalfPt: isTitle ? (srcRow?.cells[0]?.maxSzHalfPt || szHalfPt) : szHalfPt,
        font: "宋体",
        ...(srcRow?.cells[0]?.firstPPrXml
          ? { pPrXml: stripFirstLineIndentIfHeading(srcRow.cells[0].firstPPrXml) }
          : {}),
      };
      changed = true;
    }
    const keepTwo = Boolean(result.keepTwoColumns);
    if (
      !keepTwo &&
      (row.englishAfter !== undefined || (isTitle && /<w:ind\b/.test(srcRow?.cells[1]?.firstPPrXml ?? "")))
    ) {
      const targetEnText = row.englishAfter ?? srcRow?.cells[1]?.text ?? row.english;
      const enRunsSource = row.englishRuns ?? srcRow?.cells[1]?.paragraphs.flatMap((p) => p.runs);
      const enRunsValid = Boolean(
        enRunsSource &&
          enRunsSource.length > 0 &&
          normMatchKey(enRunsSource.map((r) => r.text).join("")) === normMatchKey(targetEnText),
      );
      upd.col1 = {
        ...(enRunsValid ? { runs: enRunsSource } : {}),
        text: targetEnText,
        isBlue,
        isBold: isTitle || row.semantic === "god_words" || row.semantic === "hymn_title" || row.semantic === "hymn_lyrics",
        szHalfPt: isTitle ? (srcRow?.cells[1]?.maxSzHalfPt || szHalfPt) : szHalfPt,
        font: "Times New Roman",
        ...(srcRow?.cells[1]?.firstPPrXml
          ? { pPrXml: stripFirstLineIndentIfHeading(srcRow.cells[1].firstPPrXml) }
          : {}),
      };
      changed = true;
    }

    if (keepTwo) {
      const isUnchangedCol1 =
        row.status === "skipped" ||
        (Boolean(row.targetBefore) &&
          row.targetAfter === row.targetBefore &&
          (!row.targetRuns || row.targetRuns.length === 0));
      if (!isUnchangedCol1 && (Boolean(row.targetAfter) || (row.status === "skipped" && Boolean(srcRow?.cells[1]?.text)))) {
        const runsMatchText = Boolean(
          row.targetRuns &&
            row.targetRuns.length > 0 &&
            normMatchKey(row.targetRuns.map((r) => r.text).join("")) === normMatchKey(row.targetAfter || ""),
        );
        const effectiveBold =
          row.semantic === "ellipsis" ? Boolean(srcRow?.cells[0]?.hasBold) : isBold;
        const col1PPr = stripFirstLineIndentIfHeading(
          srcRow?.cells[1]?.firstPPrXml ?? srcRow?.cells[0]?.firstPPrXml,
        );
        upd.col1 = {
          ...(runsMatchText ? { runs: row.targetRuns } : {}),
          text: row.targetAfter,
          isBlue,
          isBold: effectiveBold,
          szHalfPt,
          rtl: false,
          font: "Times New Roman",
          ...(col1PPr ? { pPrXml: col1PPr } : {}),
        };
        changed = true;
      }
    } else {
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
    }

    if (changed) rowUpdates.push(upd);
    if (row.comment?.trim() || (row.commentRuns && row.commentRuns.length > 0)) {
      comments.push({
        rowIndex: row.rowIndex,
        colIndex: row.commentColIndex ?? (keepTwo ? 1 : 2),
        text: (row.comment || "").trim(),
        ...(row.commentRuns && row.commentRuns.length > 0 ? { runs: row.commentRuns } : {}),
      });
    }
  }

  return buildUpdatedDocx(result.sourceDocx, rowUpdates, comments, {
    expandTo3Columns: !result.keepTwoColumns && result.sourceDocx.tableColumnCount === 2,
    dropEnglishColumn: Boolean(result.dropEnglishColumn),
  });
}

/**
 * Exports a native Word Track Changes (`<w:del>` + `<w:ins>`) comparison `.docx` (`_对比稿.docx`)
 * comparing each updated cell against the original manuscript cell text.
 */
export async function exportWorkflowTrackChangesDiffDocx(result: WorkflowRunResult): Promise<Uint8Array> {
  if (!result.sourceDocx) {
    throw new Error("当前运行结果没有关联源 Word 文档，无法导出对比稿 .docx");
  }
  const rtl = result.isRtl;
  const typo = getLanguageTypographySpec(result.langName);
  const diffUpdates: DocxDiffRowUpdate[] = [];
  const comments: DocxNewComment[] = [];
  const keepTwo = Boolean(result.keepTwoColumns);

  for (const row of result.rows) {
    const srcRow = result.sourceDocx.rows[row.rowIndex];
    const isTitle = row.semantic === "title";
    const isAuthor = row.semantic === "author";
    const isCitation = row.semantic === "citation";
    const titleIsBlue = isTitle && Boolean(srcRow?.cells[1]?.hasBlue || srcRow?.cells[0]?.hasBlue || !srcRow);
    const authorIsBlue = isAuthor && Boolean(srcRow?.cells[1]?.hasBlue || srcRow?.cells[0]?.hasBlue);
    const isBlue =
      titleIsBlue ||
      authorIsBlue ||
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
    const szHalfPt = isTitle
      ? typo.titleHalfPt
      : isAuthor
        ? typo.authorHalfPt
        : isCitation
          ? typo.citationHalfPt
          : typo.bodyHalfPt;
    const stripFirstLineIndentIfHeading = (xml: string | undefined): string | undefined => {
      if (!xml) return undefined;
      if (!isTitle && row.semantic !== "speaker_heading") return xml;
      return xml
        .replace(/<w:ind\b[^>]*\/>/g, "")
        .replace(/<w:ind\b[\s\S]*?<\/w:ind>/g, "");
    };

    const pPrSource = stripFirstLineIndentIfHeading(
      srcRow?.cells[2]?.firstPPrXml ??
        srcRow?.cells[1]?.firstPPrXml ??
        srcRow?.cells[0]?.firstPPrXml,
    );

    const upd: DocxDiffRowUpdate = { rowIndex: row.rowIndex };
    let changed = false;

    if (row.chineseAfter !== undefined && row.chineseAfter !== (srcRow?.cells[0]?.text ?? row.chinese)) {
      const zhRunsValid = Boolean(
        row.chineseRuns &&
          row.chineseRuns.length > 0 &&
          normMatchKey(row.chineseRuns.map((r) => r.text).join("")) === normMatchKey(row.chineseAfter),
      );
      upd.col0 = {
        beforeText: srcRow?.cells[0]?.text ?? row.chinese,
        afterSpec: {
          ...(zhRunsValid ? { runs: row.chineseRuns } : {}),
          text: row.chineseAfter,
          isBlue,
          isBold,
          szHalfPt,
          font: "宋体",
          ...(srcRow?.cells[0]?.firstPPrXml ? { pPrXml: srcRow.cells[0].firstPPrXml } : {}),
        },
      };
      changed = true;
    }

    if (!keepTwo && row.englishAfter !== undefined && row.englishAfter !== (srcRow?.cells[1]?.text ?? row.english)) {
      const enRunsValid = Boolean(
        row.englishRuns &&
          row.englishRuns.length > 0 &&
          normMatchKey(row.englishRuns.map((r) => r.text).join("")) === normMatchKey(row.englishAfter),
      );
      upd.col1 = {
        beforeText: srcRow?.cells[1]?.text ?? row.english,
        afterSpec: {
          ...(enRunsValid ? { runs: row.englishRuns } : {}),
          text: row.englishAfter,
          isBlue,
          isBold,
          szHalfPt,
          font: "Times New Roman",
          ...(srcRow?.cells[1]?.firstPPrXml ? { pPrXml: srcRow.cells[1].firstPPrXml } : {}),
        },
      };
      changed = true;
    }

    if (keepTwo) {
      const beforeEn = srcRow?.cells[1]?.text ?? row.targetBefore;
      if (row.status !== "skipped" && row.targetAfter && row.targetAfter !== beforeEn) {
        const runsMatchText = Boolean(
          row.targetRuns &&
            row.targetRuns.length > 0 &&
            normMatchKey(row.targetRuns.map((r) => r.text).join("")) === normMatchKey(row.targetAfter),
        );
        upd.col1 = {
          beforeText: beforeEn,
          afterSpec: {
            ...(runsMatchText ? { runs: row.targetRuns } : {}),
            text: row.targetAfter,
            isBlue,
            isBold: row.semantic === "ellipsis" ? Boolean(srcRow?.cells[0]?.hasBold) : isBold,
            szHalfPt,
            rtl: false,
            font: "Times New Roman",
            ...((srcRow?.cells[1]?.firstPPrXml ?? srcRow?.cells[0]?.firstPPrXml)
              ? { pPrXml: srcRow?.cells[1]?.firstPPrXml ?? srcRow?.cells[0]?.firstPPrXml }
              : {}),
          },
        };
        changed = true;
      }
    } else {
      const beforeTgt = srcRow?.cells[2]?.text ?? row.targetBefore;
      if (row.status !== "skipped" && row.targetAfter && row.targetAfter !== beforeTgt) {
        const runsMatchText = Boolean(
          row.targetRuns &&
            row.targetRuns.length > 0 &&
            normMatchKey(row.targetRuns.map((r) => r.text).join("")) === normMatchKey(row.targetAfter),
        );
        upd.col2 = {
          beforeText: beforeTgt,
          afterSpec: {
            ...(runsMatchText ? { runs: row.targetRuns } : {}),
            text: row.targetAfter,
            isBlue,
            isBold: row.semantic === "ellipsis" ? Boolean(srcRow?.cells[0]?.hasBold) : isBold,
            szHalfPt,
            rtl,
            font: typo.fontFamily,
            ...(pPrSource ? { pPrXml: pPrSource } : {}),
          },
        };
        changed = true;
      }
    }

    if (changed) diffUpdates.push(upd);
    if (row.comment?.trim() || (row.commentRuns && row.commentRuns.length > 0)) {
      comments.push({
        rowIndex: row.rowIndex,
        colIndex: row.commentColIndex ?? (keepTwo ? 1 : 2),
        text: (row.comment || "").trim(),
        ...(row.commentRuns && row.commentRuns.length > 0 ? { runs: row.commentRuns } : {}),
      });
    }
  }

  return buildTrackChangesDiffDocx(result.sourceDocx, diffUpdates, comments, {
    expandTo3Columns: !keepTwo && result.sourceDocx.tableColumnCount === 2,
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

  // 2. Collapse duplicate period after closing paren: ").." or "). ." -> ").", and Armenian "))։։" -> "))։"
  applyRe(/([)）])\s*\.\s*\.(?!\.)/g, "$1.");
  applyRe(/([)»”])\s*։\s*։+/g, "$1։");

  // 3. Remove stray period immediately after ?” or !” (e.g. sao?”. -> sao?”), unless the language uses guillemets `»` or explicit `?.”` / `?».` pattern
  if (!rule.exclamQuestionQuotePattern?.includes(".") && rule.doubleClose.trim() !== "»") {
    applyRe(/([!?！？][”"“」』])\s*\.(?!\.)/gu, "$1");
  }

  // 4. Collapse accidental double period ".." (never touching 3-dot "...") and non-ASCII duplicate sentence periods
  applyRe(/(?<!\.)\.\.(?!\.)/g, ".");
  applyRe(/。。+/g, "。");
  applyRe(/։։+/g, "։");
  applyRe(/।।+/g, "।");
  applyRe(/។។+/g, "។");
  applyRe(/။။+/g, "။");

  // 5. Quote-period outside self-heal when close quote is unambiguous (” or »)
  if (
    rule.periodMode === "outside" &&
    !rule.periodInsideQuoteNotAfterCitation &&
    (rule.doubleClose.trim() === "”" || rule.doubleClose.trim() === "»")
  ) {
    const cq = rule.doubleClose.trim();
    const escCq = cq.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const pChar = getSafePeriodChar(rule);
    const escP = pChar ? pChar.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : "\\.";
    // Before inline citation: ." (Cite). -> " (Cite). (including Armenian ։» (Cite)։ -> » (Cite)։)
    if (pChar) {
      applyRe(new RegExp(`(?<!\\.)${escP}\\s*${escCq}(\\s*\\([^()\\n]+\\)\\s*${escP})`, "gu"), `${cq}$1`);
      // Standalone quote end: ." -> ". (preserve any trailing space after period/quote!)
      applyRe(new RegExp(`(?<!\\.)${escP}${escCq}(?!\\s*\\()([ ]*${escP})?`, "gu"), `${cq}${pChar}`);
    }
  }

  // 6. Korean: never leave space between `』` and `(` (`』 (` -> `』(`)
  if (rule.langCode === "ko") {
    applyRe(/』[ ]+\(/g, "』(");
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

    const pChar = rule.sentencePeriodChar ?? ".";
    const escP = pChar ? pChar.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : "";

    // Cross-run ").." or "))։։" heal: citation run ending with ")." / ")։" followed by trailing run starting with "." / "։"
    if (escP && new RegExp(`[)）]${escP}\\s*$`).test(cur.text) && new RegExp(`^\\s*${escP}(?!\\.)`).test(nxt.text)) {
      cur.text = cur.text.replace(new RegExp(`${escP}\\s*$`), "");
      healedCount += 1;
    }

    // Cross-run accidental ".." or "։։" heal
    if (escP && new RegExp(`(?<!\\.)${escP}$`).test(cur.text) && new RegExp(`^${escP}(?!\\.)`).test(nxt.text)) {
      cur.text = cur.text.slice(0, -pChar.length);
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
      const regexCleanedR = applyLanguagePunctuationRegexCleanupsToRuns(row.targetRuns, rule);
      const healedR = healTargetRuns(regexCleanedR.runs, rule);
      row.targetRuns = healedR.runs;
      const joinedFromRuns = row.targetRuns.map((r) => r.text).join("").trim();
      const regexCleanedS = applyLanguagePunctuationRegexCleanups(joinedFromRuns, rule);
      const healedS = healStringPunctuation(regexCleanedS.text, rule);
      row.targetAfter = healedS.text;
    } else {
      const regexCleanedS = applyLanguagePunctuationRegexCleanups(row.targetAfter, rule);
      const healedS = healStringPunctuation(regexCleanedS.text, rule);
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

    // Audit 4: Official per-language punctuation-doc regex inspection ("转文章的同时也过下正则")
    const regexIssues = inspectTextWithLanguagePunctRegex(row.targetAfter, rule, [], row.chinese);
    for (const iss of regexIssues.slice(0, 2)) {
      if (iss.ruleId.endsWith("_PAIR") && auditWarnings.some((w) => w.includes("引号数量不闭合"))) {
        continue;
      }
      auditWarnings.push(`正则检查[${iss.ruleName}]：${iss.contextSnippet}`);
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

function buildHighlightedExcerptRuns(
  fullText: string,
  excerptText: string,
  szHalfPt: number,
  font: string,
): DocxRun[] {
  const cleanFull = (fullText || "").trim();
  const cleanEx = stripOuterDoubleQuotes((excerptText || "").trim()).replace(/^[«„“"『「]+\s*|\s*[»”“"』」.。։]+$/gu, "").trim();
  if (!cleanFull) return [{ text: "", szHalfPt, font }];
  if (!cleanEx || cleanEx.length < 8) {
    return [{ text: cleanFull, color: "0000FF", bold: true, szHalfPt, font }];
  }
  const idx = cleanFull.indexOf(cleanEx);
  if (idx >= 0) {
    const runs: DocxRun[] = [];
    if (idx > 0) {
      runs.push({ text: cleanFull.slice(0, idx), bold: false, szHalfPt, font });
    }
    runs.push({
      text: cleanFull.slice(idx, idx + cleanEx.length),
      color: "0000FF",
      bold: true,
      szHalfPt,
      font,
    });
    if (idx + cleanEx.length < cleanFull.length) {
      runs.push({ text: cleanFull.slice(idx + cleanEx.length), bold: false, szHalfPt, font });
    }
    return runs;
  }
  return [{ text: cleanFull, color: "0000FF", bold: true, szHalfPt, font }];
}

function findSourceTrilingualParagraphInCatalog(
  catalog: LanguageCatalog | undefined,
  searchZh: string,
  searchEn: string,
  citeHint: string,
): { paragraph: ArticleParagraph; zhCite: string; enCite: string; targetCite: string } | null {
  if (!catalog) return null;
  const qZh = stripOuterDoubleQuotes(searchZh);
  const qEn = stripOuterDoubleQuotes(searchEn);
  if (!qZh && !qEn) return null;

  if (citeHint) {
    const entry = findArticleInCatalog(catalog.articles, citeHint, citeHint, citeHint);
    if (entry) {
      const urls = [...(entry.docUrl ? [entry.docUrl] : []), ...(entry.childDocUrls ?? [])];
      const paras: ArticleParagraph[] = [];
      for (const u of urls) {
        const cached = catalog.articleDocsCache.get(u);
        if (cached) paras.push(...cached);
      }
      if (paras.length > 0) {
        const hit = matchBestParagraphSpan(paras, qZh, qEn);
        if (hit && hit.coverage >= 0.42) {
          return {
            paragraph: hit.paragraph,
            zhCite: entry.zhBracketCite || entry.zhSubtitleCite || citeHint,
            enCite: entry.enTitle || "",
            targetCite: entry.targetBracketCite || entry.targetCite || "",
          };
        }
      }
    }
  }

  for (const [, paras] of catalog.articleDocsCache.entries()) {
    const hit = matchBestParagraphSpan(paras, qZh, qEn);
    if (hit && hit.coverage >= 0.55) {
      return {
        paragraph: hit.paragraph,
        zhCite: citeHint,
        enCite: "",
        targetCite: "",
      };
    }
  }
  return null;
}

function extractContiguousBlueBlocks(runs: DocxRun[] | undefined): string[] {
  if (!runs || runs.length === 0) return [];
  const blocks: string[] = [];
  let cur = "";
  for (const r of runs) {
    if (isBlueColor(r.color)) {
      cur += r.text || "";
    } else if (/^\s+$/.test(r.text || "") && cur) {
      cur += r.text || "";
    } else {
      if (cur.trim().length >= 6) blocks.push(cur.trim());
      cur = "";
    }
  }
  if (cur.trim().length >= 6) blocks.push(cur.trim());
  return blocks;
}

/**
 * Companion God's words 3-column trilingual `.docx` exporter (`_神话段落.docx`)
 * for `1. 剧转文` and `2. 三语/中英更新`:
 * Exports all God's words passages involved in the article (preferring full matched
 * paragraphs from the single-article trilingual manuscripts when loaded, with the quoted
 * excerpt highlighted in blue+bold, and falling back to the article's 3-column God's words
 * excerpts + citations when offline).
 */
export async function exportGodWordsTrilingualDocx(
  result: WorkflowRunResult,
  catalog?: LanguageCatalog,
): Promise<Uint8Array | null> {
  if (result.workflowId !== "script-to-article" && result.workflowId !== "trilingual-update") {
    return null;
  }

  const typo = getLanguageTypographySpec(result.langName);
  const rtl = result.isRtl;
  const outRows: StandaloneTrilingualRow[] = [
    {
      isHeader: true,
      col0: {
        text: `${result.title || "文稿"} — 涉及神话三语段落（中文）`,
        isBold: true,
        szHalfPt: 24,
        font: "宋体",
      },
      col1: {
        text: "English (God's Words Passages)",
        isBold: true,
        szHalfPt: 24,
        font: "Times New Roman",
      },
      col2: {
        text: `${result.langName}（对应三语稿神话段落）`,
        isBold: true,
        szHalfPt: typo.bodyHalfPt,
        rtl,
        font: typo.fontFamily,
      },
    },
  ];

  const seenFingerprints = new Set<string>();
  const pushPassage = (
    zhBody: string,
    enBody: string,
    tgtBody: string,
    zhExcerpt: string,
    enExcerpt: string,
    tgtExcerpt: string,
    zhCite = "",
    enCite = "",
    tgtCite = "",
  ) => {
    const fp = `${normMatchKey(zhBody).slice(0, 80)}|${normMatchKey(tgtBody).slice(0, 80)}`;
    if (!zhBody.trim() && !enBody.trim() && !tgtBody.trim()) return;
    if (seenFingerprints.has(fp)) return;
    seenFingerprints.add(fp);

    outRows.push({
      col0: {
        runs: buildHighlightedExcerptRuns(zhBody, zhExcerpt, 24, "宋体"),
        font: "宋体",
      },
      col1: {
        runs: buildHighlightedExcerptRuns(enBody, enExcerpt, 24, "Times New Roman"),
        font: "Times New Roman",
      },
      col2: {
        runs: buildHighlightedExcerptRuns(tgtBody, tgtExcerpt, typo.bodyHalfPt, typo.fontFamily),
        rtl,
        font: typo.fontFamily,
      },
    });

    if (zhCite.trim() || enCite.trim() || tgtCite.trim()) {
      outRows.push({
        col0: { text: zhCite.trim(), isBlue: true, isBold: false, szHalfPt: 21, font: "宋体" },
        col1: { text: enCite.trim(), isBlue: true, isBold: false, szHalfPt: 21, font: "Times New Roman" },
        col2: {
          text: tgtCite.trim(),
          isBlue: true,
          isBold: false,
          szHalfPt: typo.citationHalfPt,
          rtl,
          font: typo.fontFamily,
        },
      });
    }
  };

  for (let i = 0; i < result.rows.length; i += 1) {
    const row = result.rows[i];
    const zhText = (row.chineseAfter ?? row.chinese ?? "").trim();
    const enText = (row.englishAfter ?? row.english ?? "").trim();
    const tgtText = (result.keepTwoColumns ? "" : row.targetAfter ?? "").trim();
    const effEn = result.keepTwoColumns ? (row.targetAfter ?? enText).trim() : enText;
    const effTgt = result.keepTwoColumns ? effEn : tgtText;
    const nextRow = i + 1 < result.rows.length ? result.rows[i + 1] : undefined;

    if (row.semantic === "god_words") {
      const nextIsCite = nextRow?.semantic === "citation";
      const zhCite = nextIsCite ? (nextRow.chineseAfter ?? nextRow.chinese ?? "").trim() : "";
      const enCite = nextIsCite
        ? (result.keepTwoColumns ? nextRow.targetAfter : nextRow.englishAfter ?? nextRow.english ?? "").trim()
        : "";
      const tgtCite = nextIsCite
        ? (result.keepTwoColumns ? enCite : nextRow.targetAfter ?? "").trim()
        : "";

      const libHit = findSourceTrilingualParagraphInCatalog(catalog, zhText, effEn, zhCite || enCite);
      if (libHit) {
        pushPassage(
          libHit.paragraph.chinese,
          libHit.paragraph.english || effEn,
          libHit.paragraph.target || effTgt,
          zhText,
          effEn,
          effTgt,
          zhCite || libHit.zhCite,
          enCite || libHit.enCite,
          tgtCite || libHit.targetCite,
        );
      } else {
        pushPassage(zhText, effEn, effTgt, zhText, effEn, effTgt, zhCite, enCite, tgtCite);
      }
      if (nextIsCite) i += 1;
      continue;
    }

    if (row.semantic === "hymn_lyrics") {
      // Only include God's words hymns (cited from 《话・...》 / The Word, Vol.), never experience hymns
      const nextCiteZh = nextRow?.semantic === "citation" ? (nextRow.chineseAfter ?? nextRow.chinese ?? "") : "";
      const nextCiteEn = nextRow?.semantic === "citation" ? (nextRow.englishAfter ?? nextRow.english ?? "") : "";
      if (!/《话[・·]|The\s+Word,\s*Vol\./i.test(`${nextCiteZh} ${nextCiteEn}`)) {
        continue;
      }
      const tgtCite = nextRow?.semantic === "citation" ? (nextRow.targetAfter ?? "") : "";
      const libHit = findSourceTrilingualParagraphInCatalog(catalog, zhText, effEn, nextCiteZh || nextCiteEn);
      if (libHit) {
        pushPassage(
          libHit.paragraph.chinese,
          libHit.paragraph.english || effEn,
          libHit.paragraph.target || effTgt,
          zhText,
          effEn,
          effTgt,
          nextCiteZh || libHit.zhCite,
          nextCiteEn || libHit.enCite,
          tgtCite || libHit.targetCite,
        );
      } else {
        pushPassage(zhText, effEn, effTgt, zhText, effEn, effTgt, nextCiteZh, nextCiteEn, tgtCite);
      }
      if (nextRow?.semantic === "citation") i += 1;
      continue;
    }

    if (row.semantic === "mixed_god_words") {
      const srcRow = result.sourceDocx?.rows[row.rowIndex];
      const zhBlueBlocks = extractContiguousBlueBlocks(
        row.chineseRuns ?? srcRow?.cells[0]?.paragraphs.flatMap((p) => p.runs),
      );
      const enBlueBlocks = extractContiguousBlueBlocks(
        result.keepTwoColumns
          ? row.targetRuns
          : row.englishRuns ?? srcRow?.cells[1]?.paragraphs.flatMap((p) => p.runs),
      );
      const tgtBlueBlocks = result.keepTwoColumns
        ? enBlueBlocks
        : extractContiguousBlueBlocks(row.targetRuns);

      // Fallback regex extraction when runs lack blue coloring
      const zhMatches =
        zhBlueBlocks.length > 0
          ? zhBlueBlocks
          : [...zhText.matchAll(/[“"][^”"]{8,}[”"](?:\s*[（(]《话[^》]+》[)）])?/g)].map((m) => m[0]);
      const enMatches =
        enBlueBlocks.length > 0
          ? enBlueBlocks
          : [...effEn.matchAll(/[“"][^”"]{10,}[”"](?:\s*\((?:The\s+Word|from\s+The\s+Word)[^)]+\))?/gi)].map(
              (m) => m[0],
            );
      const tgtMatches =
        tgtBlueBlocks.length > 0
          ? tgtBlueBlocks
          : [...effTgt.matchAll(/(?:«[\s\S]+?»|„[\s\S]+?[”“]|“[\s\S]+?”|『[\s\S]+?』)(?:\s*\([^()\n]{5,180}\))?/gu)].map(
              (m) => m[0],
            );

      const count = Math.max(zhMatches.length, enMatches.length, tgtMatches.length);
      for (let k = 0; k < count; k += 1) {
        const zPart = zhMatches[k] ?? "";
        const ePart = enMatches[k] ?? "";
        const tPart = tgtMatches[k] ?? "";
        // Skip Bible-only inline quotes (no 《话...》 and has chapter:verse like 16:26)
        if (!/《话|The\s+Word|말씀|La\s+Parole|Das\s+Wort|Слово|Lời|Riječ|Խոսք/i.test(`${zPart} ${ePart} ${tPart}`) && /\d+:\d+/.test(`${zPart} ${ePart}`)) {
          continue;
        }
        const zCiteM = /《话[^》]+》/.exec(zPart) ?? /《话[^》]+》/.exec(zhText);
        const eCiteM = /\((?:from\s+)?The\s+Word,[^)]+\)/i.exec(ePart);
        const tCiteM = /\([^()\n]{6,200}\)\s*[.。։]?$/.exec(tPart);

        const cleanZEx = zPart.replace(/\s*[（(]《话[^》]+》[)）]\s*[。.]?$/, "").trim();
        const cleanEEx = ePart.replace(/\s*\((?:from\s+)?The\s+Word,[^)]+\)\s*\.?$/i, "").trim();
        const cleanTEx = tCiteM ? tPart.slice(0, tCiteM.index).trim() : tPart;

        const libHit = findSourceTrilingualParagraphInCatalog(
          catalog,
          cleanZEx,
          cleanEEx,
          zCiteM?.[0] ?? eCiteM?.[0] ?? "",
        );
        if (libHit) {
          pushPassage(
            libHit.paragraph.chinese,
            libHit.paragraph.english || cleanEEx,
            libHit.paragraph.target || cleanTEx,
            cleanZEx,
            cleanEEx,
            cleanTEx,
            zCiteM?.[0] ?? libHit.zhCite,
            eCiteM?.[0] ?? libHit.enCite,
            tCiteM?.[0] ?? libHit.targetCite,
          );
        } else {
          pushPassage(
            cleanZEx || zPart,
            cleanEEx || ePart,
            cleanTEx || tPart,
            cleanZEx,
            cleanEEx,
            cleanTEx,
            zCiteM?.[0] ?? "",
            eCiteM?.[0] ?? "",
            tCiteM?.[0] ?? "",
          );
        }
      }
    }
  }

  if (outRows.length <= 1) return null;
  return buildStandaloneTrilingualDocx(outRows);
}
