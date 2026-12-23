import type { ArticleParagraph, LanguageCatalog } from "../catalog/catalog-types";
import { getLanguageTypographySpec } from "../catalog/special-rules";
import {
  classifyDocxRow,
  type DocxRun,
  type DocxTableRow,
  extractStyledSegmentsFromRow,
} from "../docx/docx-model";
import { stripOuterDoubleQuotes } from "../engine/punctuation";
import {
  detectSilentInternalOmission,
  findArticleInCatalog,
  matchBestParagraphSpan,
  normMatchKey,
} from "../engine/text-matcher";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import type { GeminiModelId, KeyRotationStrategy } from "../types/config";
import type { PunctuationRule } from "../types/domain";
import type { WorkflowRunResult } from "../workflows/types";

export const SUPPORTED_GEMINI_MODELS: Array<{
  id: GeminiModelId;
  label: string;
}> = [
  {
    id: "gemini-3.8-flash",
    label: "Gemini 3.8 Flash（默认推荐 · 高速高准度）",
  },
  {
    id: "gemini-4-argon",
    label: "Gemini 4 Argon（新一代推理旗舰 · 复杂截取/省略号极准）",
  },
  {
    id: "gemini-4-carbon",
    label: "Gemini 4 Carbon（最强深度推理旗舰）",
  },
  {
    id: "gemini-3.5-flash-lite",
    label: "Gemini 3.5 Flash-Lite（轻量极速省流 · 免费 Key 首选）",
  },
  {
    id: "gemini-3.1-flash-lite",
    label: "Gemini 3.1 Flash-Lite（轻量高速备用）",
  },
];

export type StructuredGeminiRunner = <T>(payload: {
  model: string;
  rotation?: KeyRotationStrategy;
  systemInstruction: string;
  userPrompt: string;
  jsonSchema: Record<string, unknown>;
}) => Promise<T>;

const NO_SPACE_LANGS = new Set(["ja", "zh", "th", "lo", "km", "my"]);

const EXCERPT_BATCH_SCHEMA: Record<string, unknown> = {
  type: "object",
  properties: {
    items: {
      type: "array",
      items: {
        type: "object",
        properties: {
          id: { type: "string" },
          segments: {
            type: "array",
            items: { type: "string" },
            description:
              "Exact verbatim substring(s) copied character-for-character from fullTargetParagraph matching quotedChinese/quotedEnglish. Use 1 element for a contiguous quote, or multiple elements if quotedChinese contains …… omission.",
          },
          hasSubjectModification: {
            type: "boolean",
            description: "True ONLY if quotedChinese altered words/pronouns compared to fullChineseParagraph.",
          },
        },
        required: ["id", "segments"],
      },
    },
  },
  required: ["items"],
};

interface ExcerptBatchResponse {
  items: Array<{
    id: string;
    segments: string[];
    hasSubjectModification?: boolean;
  }>;
}

interface PendingExcerptItem {
  id: string;
  keyZh: string;
  keyEn: string;
  quotedChinese: string;
  quotedEnglish: string;
  fullChinese: string;
  fullEnglish: string;
  fullTarget: string;
  hasEllipsis: boolean;
  isBeforeEllipsis?: boolean;
}

interface SilentOmissionGroup {
  keyZh: string;
  keyEn: string;
  part1KeyZh: string;
  part1KeyEn: string;
  part2KeyZh: string;
  part2KeyEn: string;
  fullTarget: string;
  omittedSourceHint: string;
}

/**
 * Verifies that `candidate` is a 100% verbatim substring of `fullTarget`.
 * If minor whitespace/quote differences exist, snaps directly onto `fullTarget`'s exact character offsets.
 * Returns null if `candidate` is not a genuine substring of `fullTarget` (preventing any AI hallucination/paraphrase).
 */
export function snapSegmentToVerbatimSource(
  candidate: string,
  fullTarget: string,
  opts?: {
    startsNewSentence?: boolean;
    isHeadCropped?: boolean;
    droppedLeadingConnective?: boolean;
    isBeforeEllipsis?: boolean;
    quotedEnglish?: string;
  },
): string | null {
  const cleanCand = (candidate || "")
    .replace(/\[[a-z]\]/g, "")
    .trim()
    .replace(/^(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)\s*|\s*(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)$/g, "")
    .trim();
  const cleanFull = (fullTarget || "").replace(/\[[a-z]\]/g, "");
  if (!cleanCand || !cleanFull) return null;

  // Build normalized alphanumeric/letter-to-original-index map (ignoring whitespace, punctuation, quotes & folding œ/æ/diacritics)
  // while snapping back onto 100% verbatim offsets in `cleanFull`!
  const foldLetters = (ch: string): string => {
    const low = ch.toLowerCase();
    if (low === "œ") return "oe";
    if (low === "æ") return "ae";
    const base = low.normalize("NFD").replace(/\p{M}+/gu, "");
    return /[\p{L}\p{N}]/u.test(base) ? base : "";
  };

  const normChars: string[] = [];
  const origIndices: number[] = [];
  const origEndIndices: number[] = [];
  for (let i = 0; i < cleanFull.length; i += 1) {
    const folded = foldLetters(cleanFull[i]);
    if (!folded) continue;
    for (let fi = 0; fi < folded.length; fi += 1) {
      normChars.push(folded[fi]);
      origIndices.push(i);
      origEndIndices.push(i + cleanFull[i].length);
    }
  }
  const normFull = normChars.join("");

  const normCand = [...cleanCand].map(foldLetters).join("");
  if (normCand.length < 4) return null;

  let startOrig = -1;
  let endOrig = -1;

  const hitIdx = normFull.indexOf(normCand);
  if (hitIdx >= 0) {
    startOrig = origIndices[hitIdx];
    endOrig = origEndIndices[hitIdx + normCand.length - 1];
  } else if (normCand.length >= 28) {
    const anchorLen = Math.min(20, Math.floor(normCand.length / 3));
    const headAnchor = normCand.slice(0, anchorLen);
    const tailAnchor = normCand.slice(-anchorLen);
    const hPos = normFull.indexOf(headAnchor);
    if (hPos >= 0) {
      const tPos = normFull.indexOf(tailAnchor, hPos + headAnchor.length - 4);
      if (tPos >= hPos && tPos + tailAnchor.length - hPos <= normCand.length * 1.45) {
        startOrig = origIndices[hPos];
        endOrig = origEndIndices[tPos + tailAnchor.length - 1];
      }
    }
  }

  if (startOrig < 0 || endOrig < 0) return null;

  // Extend endOrig to include immediate closing paren / question / exclamation mark in cleanFull (e.g. `Êtes-vous ainsi ?` or `(Non.)`)
  while (endOrig < cleanFull.length && /^[\s\u00A0]*[?!)）]/u.test(cleanFull.slice(endOrig, endOrig + 3))) {
    const mP = /^[\s\u00A0]*[?!)）]/u.exec(cleanFull.slice(endOrig, endOrig + 3));
    if (!mP) break;
    endOrig += mP[0].length;
  }

  // If this segment immediately precedes an ellipsis (`……` / `[…]`) and `cleanFull` has a semicolon right here (e.g. French `aussi ;`), preserve it!
  if (opts?.isBeforeEllipsis) {
    const mSemi = /^[\s\u00A0]*;/u.exec(cleanFull.slice(endOrig, endOrig + 4));
    if (mSemi) {
      endOrig += mSemi[0].length;
    }
  }

  // Snap back to sentence-initial capitalized clause (up to 260 chars, e.g. revised multi-clause opening "Si tu consacres..., si tu ne penses..., si ton cœur...") ONLY when source was NOT head-cropped!
  if (opts?.startsNewSentence !== false && !opts?.isHeadCropped && /^\p{Ll}/u.test(cleanFull[startOrig] ?? "")) {
    const lookbackStart = Math.max(0, startOrig - 260);
    const prefixWindow = cleanFull.slice(lookbackStart, startOrig);
    const mSentHead = /(?:^|[.!?。！？][”"»“')）]?\s+)(\p{Lu}[^.!?。！？\n]{0,250})$/u.exec(prefixWindow);
    if (mSentHead) {
      startOrig -= mSentHead[1].length;
    }
  }

  // Include sentence-final punctuation if immediately present in cleanFull (either `.` directly or `.` right after closing quote `”.`)
  let sliced = cleanFull.slice(startOrig, endOrig).trim();
  const cleanQEn = stripOuterDoubleQuotes(opts?.quotedEnglish || "").trim();

  // If source dropped a short sentence-initial connective (e.g. `当然，` / `Naturally, ` / `所以，` / `Therefore, `)
  // yet AI returned from the full sentence start (`"Naturellement, les parents..."` / `"Par conséquent, si les parents..."`), strip that leading connective!
  if (opts?.droppedLeadingConnective) {
    const atSentenceStart =
      startOrig === 0 || /[.!?。！？][”"»“')）]?\s+$/u.test(cleanFull.slice(Math.max(0, startOrig - 6), startOrig));
    if (atSentenceStart) {
      const mConn = /^[^,，.!?:：;；“"«„\n]{2,26},\s+([\s\S]{15,})$/u.exec(sliced);
      if (mConn) {
        sliced = mConn[1].trim();
      }
    }
  }

  // When source quote cropped a leading conjunction/clause (e.g. "En outre, dans..." -> "Dans..."), capitalize the new leading letter if English starts uppercase
  if (opts?.isHeadCropped && (!cleanQEn || /^\p{Lu}/u.test(cleanQEn))) {
    sliced = sliced.replace(/^(\s*)(\p{Ll})/u, (_m, ws: string, ch: string) => `${ws}${ch.toUpperCase()}`);
  }
  if (!/[.!?。！？]$/.test(sliced)) {
    if (cleanFull[endOrig] === ".") {
      return `${sliced}.`;
    }
    if (/^[”"»“'’]\./u.test(cleanFull.slice(endOrig, endOrig + 2))) {
      return `${sliced}.`;
    }
  }

  return sliced;
}

export function collectQuotedPassagesFromDocxRows(
  rows: DocxTableRow[],
): Array<{ zh: string; en: string; citationHint?: string }> {
  const out: Array<{ zh: string; en: string; citationHint?: string }> = [];
  for (let ri = 0; ri < rows.length; ri += 1) {
    const row = rows[ri];
    const sem = classifyDocxRow(row);
    if (sem === "mixed_god_words") {
      const segs = extractStyledSegmentsFromRow(row);
      for (const s of segs) {
        if (s.kind === "god_words_block" && (s.bodyZh || s.bodyEn)) {
          // Skip inline book/article titles like `《你到底是忠于谁的人呢？》` (no inline citation) — they are title lookups, not body excerpts!
          const isInlineBookTitle =
            (s.prefixZh?.includes("《") || /^《[^》]+》$/.test((s.bodyZh || s.zhText || "").trim())) &&
            !s.citationZh &&
            !s.citationEn;
          if (isInlineBookTitle) continue;
          const citeHint = (s.citationZh || s.citationEn || "").trim() || undefined;
          out.push({ zh: s.bodyZh || "", en: s.bodyEn || "", ...(citeHint ? { citationHint: citeHint } : {}) });
        }
      }
    } else if (sem === "god_words") {
      const zh = row.cells[0]?.text ?? "";
      const en = row.cells[1]?.text ?? "";
      const nextRow = ri + 1 < rows.length ? rows[ri + 1] : undefined;
      const nextSem = nextRow ? classifyDocxRow(nextRow) : "dialogue";
      const citeHint =
        nextSem === "citation"
          ? `${nextRow?.cells[0]?.text ?? ""} ${nextRow?.cells[1]?.text ?? ""}`.trim() || undefined
          : undefined;
      if (zh || en) out.push({ zh, en, ...(citeHint ? { citationHint: citeHint } : {}) });
    } else if (sem === "hymn_lyrics") {
      const zh = (row.cells[0]?.text ?? "").trim().replace(/^(?:\d+[\s\u3000]+|伴唱[：:]\s*)/, "");
      const en = (row.cells[1]?.text ?? "").trim().replace(/^(?:\d+\s+|Chorus:\s*)/i, "");
      if (zh || en) out.push({ zh, en });
    }
  }
  return out;
}

export function isPlausibleExcerptLength(
  targetText: string,
  quotedZh: string,
  quotedEn: string,
  langCode: string,
): boolean {
  const tgtLen = (targetText || "").trim().length;
  if (tgtLen < 4) return false;
  const qEnLen = stripOuterDoubleQuotes(quotedEn || "").trim().length;
  const qZhLen = normMatchKey(stripOuterDoubleQuotes(quotedZh || ""));
  const isCompactScript = /^(?:zh|ja|ko|th|my|km|lo)/i.test(langCode);

  if (qEnLen >= 40 && !isCompactScript) {
    const minEnRatio = qEnLen >= 80 ? 0.68 : 0.5;
    if (tgtLen < qEnLen * minEnRatio || tgtLen > qEnLen * 2.45) {
      return false;
    }
  }
  if (qZhLen.length >= 16) {
    const minFactor = isCompactScript ? 0.5 : 1.05;
    const maxFactor = isCompactScript ? 3.2 : 9.0;
    if (tgtLen < qZhLen.length * minFactor || tgtLen > qZhLen.length * maxFactor) {
      return false;
    }
  }
  return true;
}

export function runWithAbortAndHeartbeat<T>(
  work: () => Promise<T>,
  opts: {
    signal?: AbortSignal;
    waitLabel?: string;
    onHeartbeat?: (elapsedSec: number, message: string) => void;
  } = {},
): Promise<T> {
  const { signal, waitLabel = "模型响应", onHeartbeat } = opts;
  if (signal?.aborted) {
    return Promise.reject(new Error("任务已手动停止"));
  }
  return new Promise<T>((resolve, reject) => {
    let settled = false;
    const t0 = Date.now();
    const timer = onHeartbeat
      ? setInterval(() => {
          if (settled) return;
          const sec = Math.max(1, Math.round((Date.now() - t0) / 1000));
          onHeartbeat(sec, `正在等待${waitLabel}，已等 ${sec} 秒（仍在运行中，未卡死）...`);
        }, 15000)
      : null;

    const cleanup = () => {
      if (timer) clearInterval(timer);
      if (signal) signal.removeEventListener("abort", onAbort);
    };

    const onAbort = () => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(new Error("任务已手动停止"));
    };

    if (signal) {
      signal.addEventListener("abort", onAbort, { once: true });
    }

    work().then(
      (val) => {
        if (settled) return;
        settled = true;
        cleanup();
        resolve(val);
      },
      (err) => {
        if (settled) return;
        settled = true;
        cleanup();
        reject(err);
      },
    );
  });
}

export async function precomputeAiExcerptsIntoCatalog(
  quotes: Array<{ zh: string; en: string; citationHint?: string }>,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
  opts: {
    enabled: boolean;
    hasKeys: boolean;
    model: string;
    rotation?: KeyRotationStrategy;
    runner?: StructuredGeminiRunner;
    signal?: AbortSignal;
    onLog?: (level: "info" | "warn" | "error", msg: string) => void;
    onProgress?: (doneBatches: number, totalBatches: number) => void;
  },
): Promise<number> {
  if (opts.signal?.aborted) throw new Error("任务已手动停止");
  if (!catalog || !opts.enabled || !opts.hasKeys || quotes.length === 0) return 0;
  if (catalog.articleDocsCache.size === 0 && (!catalog.fellowshipDocsCache || catalog.fellowshipDocsCache.size === 0)) {
    return 0;
  }

  catalog.aiVerifiedExcerpts = catalog.aiVerifiedExcerpts ?? new Map();
  const bibleAsParas: ArticleParagraph[] = [
    ...(catalog.bibleEntries ?? []),
    ...(catalog.catholicBibleEntries ?? []),
    ...(catalog.onlineBibleEntries ?? []),
  ].map((b) => ({
    chinese: b.chinese,
    english: b.english,
    target: b.targetText,
  }));

  const pending: PendingExcerptItem[] = [];
  const silentGroups: SilentOmissionGroup[] = [];
  const seenKeys = new Set<string>();

  for (let i = 0; i < quotes.length; i += 1) {
    const cleanZh = (quotes[i].zh || "")
      .replace(/^(?:(?:全能神说|神说|主耶稣说|耶和华说)[：:]\s*|[^“"«„「『:：]{1,36}[：:]\s*(?=[“"«„「『]))/u, "")
      .trim();
    const cleanEn = (quotes[i].en || "")
      .replace(/^(?:(?:Almighty God says|God says|The Lord Jesus says|Jehovah says)\s*[:：,]\s*|[^“"«„"':]{1,42}:\s*(?=[“"«„"']))/iu, "")
      .trim();
    const searchZh = stripOuterDoubleQuotes(cleanZh).trim();
    const searchEn = stripOuterDoubleQuotes(cleanEn).trim();
    const keyZh = normMatchKey(searchZh);
    const keyEn = normMatchKey(searchEn);
    const dedupeKey = keyZh || keyEn;
    if (!dedupeKey || seenKeys.has(dedupeKey)) continue;
    if (catalog.aiVerifiedExcerpts.has(keyZh) || (keyEn && catalog.aiVerifiedExcerpts.has(keyEn))) continue;
    seenKeys.add(dedupeKey);

    const findBestParaForQuote = (qZh: string, qEn: string, citeHint?: string): ArticleParagraph | null => {
      const hintedEntry = citeHint ? findArticleInCatalog(catalog.articles, citeHint) : null;
      const hintedUrls = new Set<string>(
        hintedEntry ? [hintedEntry.docUrl, ...(hintedEntry.childDocUrls ?? [])].filter(Boolean) : [],
      );
      const hintedSets: ArticleParagraph[][] = [];
      const restSets: ArticleParagraph[][] = [];
      for (const [u, paras] of catalog.articleDocsCache.entries()) {
        if (hintedUrls.has(u)) hintedSets.push(paras);
        else restSets.push(paras);
      }
      if (catalog.fellowshipDocsCache) restSets.push(...catalog.fellowshipDocsCache.values());
      if (bibleAsParas.length > 0) restSets.push(bibleAsParas);

      const pickTop = (sets: ArticleParagraph[][]): ArticleParagraph | null => {
        let bestCov = -1;
        let bestP: ArticleParagraph | null = null;
        for (const paras of sets) {
          const hit = matchBestParagraphSpan(paras, qZh, qEn);
          if (hit && hit.paragraph.target.trim() && hit.coverage > bestCov) {
            bestCov = hit.coverage;
            bestP = hit.paragraph;
            if (bestCov >= 0.999) break;
          }
        }
        return bestP;
      };

      return pickTop(hintedSets) ?? pickTop(restSets);
    };

    const matchedPara = findBestParaForQuote(searchZh, searchEn, quotes[i].citationHint);
    if (!matchedPara || !matchedPara.target.trim()) continue;

    const fullKeyZh = normMatchKey(matchedPara.chinese);
    const fullKeyEn = normMatchKey(matchedPara.english);
    const hasEllipsis = /(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)/.test(`${searchZh} ${searchEn}`);

    // Skip AI ONLY if the quote matches 100% of the entire paragraph cell from first char to last char (zero head/tail crop!)
    const isFullCellVerbatim =
      !hasEllipsis &&
      Boolean(
        (keyZh && fullKeyZh && keyZh === fullKeyZh) &&
          (!keyEn || !fullKeyEn || keyEn === fullKeyEn),
      );
    if (isFullCellVerbatim) continue;

    // If explicit mid-quote ellipsis (…… / ...) is present, ALSO queue each sub-part independently for 100% boundary precision!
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
        for (let pi = 0; pi < zhParts.length; pi += 1) {
          const pZh = zhParts[pi];
          const pEn = enParts[pi] ?? "";
          const pkZh = normMatchKey(pZh);
          const pkEn = normMatchKey(pEn);
          if (!pkZh || seenKeys.has(pkZh)) continue;
          seenKeys.add(pkZh);
          const subPara = findBestParaForQuote(pZh, pEn, quotes[i].citationHint);
          if (subPara && subPara.target.trim()) {
            const subFullKeyZh = normMatchKey(subPara.chinese);
            // If this sub-part already equals 100% of its matched paragraph(s) in Chinese, skip AI so a 3,000-char part is never truncated by LLM output limits!
            if (pkZh && subFullKeyZh && pkZh === subFullKeyZh) continue;
            pending.push({
              id: `q_${pending.length + 1}`,
              keyZh: pkZh,
              keyEn: pkEn,
              quotedChinese: pZh,
              quotedEnglish: pEn,
              fullChinese: subPara.chinese,
              fullEnglish: subPara.english,
              fullTarget: subPara.target,
              hasEllipsis: false,
              isBeforeEllipsis: pi < zhParts.length - 1,
            });
          }
        }
        continue;
      }
    }

    // Detect silent internal adaptation omission (e.g. hymn adapted from prose omitting "When that day comes, I believe there will be some people who say: “")
    if (!hasEllipsis) {
      const silentZh = detectSilentInternalOmission(searchZh, matchedPara.chinese);
      const silentEn = detectSilentInternalOmission(searchEn, matchedPara.english);
      if (silentZh || silentEn) {
        const p1Zh = silentZh?.part1 ?? "";
        const p2Zh = silentZh?.part2 ?? "";
        const p1En = silentEn?.part1 ?? "";
        const p2En = silentEn?.part2 ?? "";
        const p1KeyZh = normMatchKey(p1Zh);
        const p1KeyEn = normMatchKey(p1En);
        const p2KeyZh = normMatchKey(p2Zh);
        const p2KeyEn = normMatchKey(p2En);

        const enqueuePart = (qZh: string, qEn: string, kZ: string, kE: string) => {
          const dk = kZ || kE;
          if (!dk || seenKeys.has(dk)) return;
          seenKeys.add(dk);
          pending.push({
            id: `q_${pending.length + 1}`,
            keyZh: kZ,
            keyEn: kE,
            quotedChinese: qZh,
            quotedEnglish: qEn,
            fullChinese: matchedPara!.chinese,
            fullEnglish: matchedPara!.english,
            fullTarget: matchedPara!.target,
            hasEllipsis: false,
          });
        };

        enqueuePart(p1Zh, p1En, p1KeyZh, p1KeyEn);
        enqueuePart(p2Zh, p2En, p2KeyZh, p2KeyEn);
        silentGroups.push({
          keyZh,
          keyEn,
          part1KeyZh: p1KeyZh,
          part1KeyEn: p1KeyEn,
          part2KeyZh: p2KeyZh,
          part2KeyEn: p2KeyEn,
          fullTarget: matchedPara.target,
          omittedSourceHint: silentEn?.omittedSource || silentZh?.omittedSource || "",
        });
        continue;
      }
    }

    pending.push({
      id: `q_${pending.length + 1}`,
      keyZh,
      keyEn,
      quotedChinese: searchZh,
      quotedEnglish: searchEn,
      fullChinese: matchedPara.chinese,
      fullEnglish: matchedPara.english,
      fullTarget: matchedPara.target,
      hasEllipsis,
    });
  }

  if (pending.length === 0) return 0;

  const runner: StructuredGeminiRunner = opts.runner ?? ((p) => hostBridge.callGeminiStructured(p));
  const systemInstruction = [
    `You are a strict verbatim scripture excerpt extractor for ${rule.langName}.`,
    `Each item gives you:`,
    `1. quotedChinese / quotedEnglish: the exact passage quoted in an article.`,
    `2. fullChineseParagraph / fullEnglishParagraph / fullTargetParagraph: the official full paragraph from the canonical ${rule.langName} manuscript.`,
    `CRITICAL RULES:`,
    `- Extract ONLY the exact verbatim substring(s) from fullTargetParagraph that translate quotedChinese / quotedEnglish.`,
    `- NEVER translate on your own, NEVER paraphrase, NEVER alter even a single character or punctuation mark inside fullTargetParagraph.`,
    `- Match BOTH quotedChinese AND quotedEnglish! Preserve sentence-initial conjunctions/connectives (e.g., "Nếu ", "Hơn nữa, ") when quotedEnglish starts at the beginning of that sentence.`,
    `- Do NOT include any extra sentences before the quote starts or after the quote ends.`,
    `- If parenthetical responses like "(No.)" / "(Yes.)" / "（不是。）" ARE present inside quotedChinese/quotedEnglish, KEEP the corresponding "(Non.)" / "(Oui.)" inside the single contiguous excerpt; exclude them ONLY if they appear after the quote has already ended.`,
    `- If quotedChinese skips an internal narrative clause inside fullChineseParagraph (such as hymn lyrics omitting "When that day comes, some will say: “"), return the verbatim before-clause and after-clause substrings as separate elements in segments[].`,
  ].join("\n");

  let verifiedTotal = 0;
  const hasLongPara = pending.some((p) => p.fullTarget.length > 1800);
  const BATCH_SIZE = hasLongPara ? 3 : 6;
  const totalBatches = Math.ceil(pending.length / BATCH_SIZE);
  let doneBatches = 0;

  for (let offset = 0; offset < pending.length; offset += BATCH_SIZE) {
    if (opts.signal?.aborted) throw new Error("任务已手动停止");
    const chunk = pending.slice(offset, offset + BATCH_SIZE);
    const userPrompt = JSON.stringify(
      chunk.map((it) => ({
        id: it.id,
        quotedChinese: it.quotedChinese,
        quotedEnglish: it.quotedEnglish,
        fullChineseParagraph: it.fullChinese,
        fullEnglishParagraph: it.fullEnglish,
        fullTargetParagraph: it.fullTarget,
      })),
      null,
      2,
    );

    try {
      const callMsg = `正在调用 ${opts.model} 精准对齐截取 ${chunk.length} 段单篇神的话 (${doneBatches + 1}/${totalBatches})...`;
      diagLog.info("Gemini AI 摘取", callMsg);
      opts.onLog?.("info", callMsg);
      const resp = await runWithAbortAndHeartbeat(
        () =>
          runner<ExcerptBatchResponse>({
            model: opts.model,
            rotation: opts.rotation,
            systemInstruction,
            userPrompt,
            jsonSchema: EXCERPT_BATCH_SCHEMA,
          }),
        {
          signal: opts.signal,
          waitLabel: `${opts.model} 模型响应`,
          onHeartbeat: (_sec, hbMsg) => {
            opts.onLog?.("info", hbMsg);
          },
        },
      );

      for (const item of chunk) {
        const aiHit = resp?.items?.find((x) => x.id === item.id);
        if (!aiHit || !Array.isArray(aiHit.segments) || aiHit.segments.length === 0) continue;

        const snappedSegs: string[] = [];
        let allValid = true;
        for (let si = 0; si < aiHit.segments.length; si += 1) {
          const rawSeg = aiHit.segments[si];
          const startsNew = si === 0 ? !/^(?:\[\.\.\.\]|\[…\]|\(\.\.\.\)|\(…\)|……|\.\.\.|…)/.test(item.quotedChinese) : true;
          const detectHeadCropDetail = (): { isHeadCropped: boolean; droppedLeadingConnective: boolean } => {
            if (si > 0) return { isHeadCropped: false, droppedLeadingConnective: false };
            const qEnClean = stripOuterDoubleQuotes(item.quotedEnglish || "").trim();
            const fEnLow = (item.fullEnglish || "").toLowerCase();
            for (const plen of [24, 16, 10]) {
              if (qEnClean.length >= plen) {
                const pos = fEnLow.indexOf(qEnClean.slice(0, plen).toLowerCase());
                if (pos === 0) return { isHeadCropped: false, droppedLeadingConnective: false };
                if (pos > 0) {
                  const beforeWindow = item.fullEnglish || "";
                  const lastSentEnd = Math.max(
                    beforeWindow.lastIndexOf(". ", pos),
                    beforeWindow.lastIndexOf("? ", pos),
                    beforeWindow.lastIndexOf("! ", pos),
                  );
                  const sentStart = lastSentEnd >= 0 ? lastSentEnd + 2 : 0;
                  const droppedEn = beforeWindow.slice(sentStart, pos);
                  const isCropped = !/[.!?][”"»“'’)]?$/.test(droppedEn.trimEnd());
                  const isShortConn = isCropped && /^[^.!?:;\n]{2,26},\s*$/.test(droppedEn);
                  return { isHeadCropped: isCropped, droppedLeadingConnective: isShortConn };
                }
              }
            }
            const qZhClean = stripOuterDoubleQuotes(item.quotedChinese || "").trim();
            for (const zlen of [8, 5, 3]) {
              if (qZhClean.length >= zlen) {
                const zpos = (item.fullChinese || "").indexOf(qZhClean.slice(0, zlen));
                if (zpos === 0) return { isHeadCropped: false, droppedLeadingConnective: false };
                if (zpos > 0) {
                  const beforeWindowZh = item.fullChinese || "";
                  let sentStartZh = zpos;
                  while (sentStartZh > 0 && !/[。！？!?]/.test(beforeWindowZh[sentStartZh - 1])) {
                    sentStartZh -= 1;
                  }
                  const droppedZh = beforeWindowZh.slice(sentStartZh, zpos);
                  const isCropped = droppedZh.trim().length > 0;
                  const isShortConn = isCropped && /^[^。！？!?：:；;\n]{1,10}[，,]\s*$/.test(droppedZh);
                  return { isHeadCropped: isCropped, droppedLeadingConnective: isShortConn };
                }
              }
            }
            return { isHeadCropped: false, droppedLeadingConnective: false };
          };
          const headCropInfo = detectHeadCropDetail();
          const snapped = snapSegmentToVerbatimSource(rawSeg, item.fullTarget, {
            startsNewSentence: startsNew,
            isHeadCropped: headCropInfo.isHeadCropped,
            droppedLeadingConnective: headCropInfo.droppedLeadingConnective,
            isBeforeEllipsis: Boolean(item.isBeforeEllipsis || (item.hasEllipsis && si < aiHit.segments.length - 1)),
            quotedEnglish: item.quotedEnglish,
          });
          if (!snapped) {
            allValid = false;
            break;
          }
          snappedSegs.push(snapped);
        }

        if (!allValid || snappedSegs.length === 0) {
          diagLog.warn("Gemini AI 校验", `片段 ${item.id} 未通过 100% 原文逐字校验，已回退规则截取`);
          continue;
        }

        const ell = rule.ellipsis || "…";
        const joiner = item.hasEllipsis
          ? NO_SPACE_LANGS.has(rule.langCode)
            ? ell
            : ` ${ell} `
          : NO_SPACE_LANGS.has(rule.langCode)
            ? ""
            : " ";
        const joinedTarget = snappedSegs.join(joiner).trim();
        if (!isPlausibleExcerptLength(joinedTarget, item.quotedChinese, item.quotedEnglish, rule.langCode)) {
          diagLog.warn(
            "Gemini AI 校验",
            `片段 ${item.id} 长度比例异常 (译文 ${joinedTarget.length} 字符 vs 英文 ${item.quotedEnglish.length} 字符)，已自动回退本地精准截取`,
          );
          continue;
        }
        const entryVal = {
          targetText: joinedTarget,
          hasEllipsisOrMod: Boolean(item.hasEllipsis || aiHit.hasSubjectModification || snappedSegs.length > 1),
        };
        if (item.keyZh) catalog.aiVerifiedExcerpts.set(item.keyZh, entryVal);
        if (item.keyEn) catalog.aiVerifiedExcerpts.set(item.keyEn, entryVal);
        verifiedTotal += 1;
      }
    } catch (err) {
      if (opts.signal?.aborted || (err instanceof Error && err.message === "任务已手动停止")) {
        throw new Error("任务已手动停止");
      }
      const warnMsg = `AI 精准截取请求异常（已安全回退规则截取）：${err instanceof Error ? err.message : String(err)}`;
      diagLog.warn("Gemini AI 摘取", warnMsg);
      opts.onLog?.("warn", warnMsg);
    }
    doneBatches += 1;
    opts.onProgress?.(doneBatches, totalBatches);
  }

  // Stitch silent internal adaptation omissions cleanly without ellipsis and record exact removed target phrase for human review
  for (const grp of silentGroups) {
    const hit1 =
      (grp.part1KeyZh ? catalog.aiVerifiedExcerpts.get(grp.part1KeyZh) : undefined) ??
      (grp.part1KeyEn ? catalog.aiVerifiedExcerpts.get(grp.part1KeyEn) : undefined);
    const hit2 =
      (grp.part2KeyZh ? catalog.aiVerifiedExcerpts.get(grp.part2KeyZh) : undefined) ??
      (grp.part2KeyEn ? catalog.aiVerifiedExcerpts.get(grp.part2KeyEn) : undefined);
    if (!hit1?.targetText || !hit2?.targetText) continue;

    const joiner = NO_SPACE_LANGS.has(rule.langCode) ? "" : " ";
    const joinedTarget = `${hit1.targetText.trim()}${joiner}${hit2.targetText.trim()}`.trim();

    // Locate the exact omitted target span between hit1 and hit2 in fullTarget for transparent human review
    const cleanFull = grp.fullTarget.replace(/\[[a-z]\]/g, "");
    const end1 = cleanFull.indexOf(hit1.targetText.trim().replace(/\.$/, ""));
    const start2 = cleanFull.indexOf(hit2.targetText.trim().slice(0, Math.min(28, hit2.targetText.trim().length)));
    let removedGap = "";
    if (end1 >= 0 && start2 > end1) {
      const approxAfter1 = end1 + hit1.targetText.trim().replace(/\.$/, "").length;
      removedGap = cleanFull
        .slice(approxAfter1, start2)
        .replace(/^[.!?。！？\s]+/, "")
        .trim();
    }
    const detail = removedGap
      ? `AI 已对照中英底稿自动纠正：删去原单篇中英文已省去的过渡语「${removedGap}」及未闭合引号，使外文与英文完全对应，请人工检查确认`
      : `AI 已对照中英底稿自动纠正：同步删去原单篇中间省去的过渡语（${grp.omittedSourceHint}）及多余引号，请人工检查确认`;

    const stitchedVal = {
      targetText: joinedTarget,
      hasEllipsisOrMod: true,
      correctionDetail: detail,
    };
    if (grp.keyZh) catalog.aiVerifiedExcerpts.set(grp.keyZh, stitchedVal);
    if (grp.keyEn) catalog.aiVerifiedExcerpts.set(grp.keyEn, stitchedVal);
    verifiedTotal += 1;
  }

  if (verifiedTotal > 0) {
    diagLog.info("Gemini AI 摘取", `已完成 ${verifiedTotal}/${pending.length} 段神的话精准逐字截取并 100% 原文核验通过`);
  }
  return verifiedTotal;
}

const REPAIR_FLAGGED_SCHEMA: Record<string, unknown> = {
  type: "object",
  properties: {
    items: {
      type: "array",
      items: {
        type: "object",
        properties: {
          id: { type: "string" },
          correctedTarget: {
            type: "string",
            description:
              "Corrected target-language text aligned strictly to english/chinese, preserving existing target wording while removing omitted transitional clauses or fixing unclosed quotes.",
          },
          explanationZh: {
            type: "string",
            description:
              "Concise Simplified Chinese explanation naming the exact phrase/quote corrected so a human reviewer can verify easily.",
          },
        },
        required: ["id", "correctedTarget", "explanationZh"],
      },
    },
  },
  required: ["items"],
};

interface RepairFlaggedResponse {
  items: Array<{
    id: string;
    correctedTarget: string;
    explanationZh: string;
  }>;
}

function rebuildRunsForRepairedRow(
  semantic: string,
  correctedText: string,
  langName: string,
): DocxRun[] {
  const typo = getLanguageTypographySpec(langName);
  if (semantic === "hymn_lyrics") {
    const numM = /^([0-9०-९၀-၉០-៩]+[\s\u3000]+)([\s\S]+)$/.exec(correctedText);
    if (numM) {
      return [
        { text: numM[1], color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
        { text: numM[2], color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
      ];
    }
    return [{ text: correctedText, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily }];
  }
  if (semantic === "god_words") {
    const mPrefix = /^([^“"«„「『]{1,50}?[:：]\s*[“"«„「『])([\s\S]+?)([”"»“」』][^\s]*)$/.exec(correctedText);
    if (mPrefix) {
      return [
        { text: mPrefix[1], color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
        { text: mPrefix[2], color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
        { text: mPrefix[3], color: "0000FF", bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily },
      ];
    }
    return [{ text: correctedText, color: "0000FF", bold: true, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily }];
  }
  return [{ text: correctedText, bold: false, szHalfPt: typo.bodyHalfPt, font: typo.fontFamily }];
}

/**
 * Post-assembly AI self-check repair pass:
 * Automatically repairs rows flagged for unbalanced quotes (e.g. Left 1 / Right 0 from an adapted
 * prose-to-hymn transitional clause that English omitted) or quote-boundary mismatches, aligns them
 * strictly to the English column, and writes a clear Chinese human-review note & Word comment.
 */
export async function repairFlaggedRowsWithAi(
  result: WorkflowRunResult,
  rule: PunctuationRule,
  opts: {
    enabled: boolean;
    hasKeys: boolean;
    model: string;
    rotation?: KeyRotationStrategy;
    runner?: StructuredGeminiRunner;
    signal?: AbortSignal;
    onLog?: (level: "info" | "warn" | "error", msg: string) => void;
  },
): Promise<number> {
  if (opts.signal?.aborted) throw new Error("任务已手动停止");
  if (!opts.enabled || !opts.hasKeys) return 0;

  const flagged = result.rows.filter(
    (r) =>
      r.targetAfter &&
      !r.targetAfter.includes("[待") &&
      r.comment &&
      /左右双引号数量不闭合|引文开头为小写字母/.test(r.comment),
  );
  if (flagged.length === 0) return 0;

  const runner: StructuredGeminiRunner = opts.runner ?? ((p) => hostBridge.callGeminiStructured(p));
  const openQ = rule.doubleOpen.trim();
  const closeQ = rule.doubleClose.trim();

  const systemInstruction = [
    `You are a precision multilingual editorial QA corrector for ${rule.langName} (outer quotes: ${openQ} ... ${closeQ}).`,
    `Each item has chinese, english (authoritative reference), currentTarget, and warningReason.`,
    `CRITICAL RULES:`,
    `- Keep 100% of the existing ${rule.langName} vocabulary and sentences intact — NEVER re-translate sentences!`,
    `- ONLY fix the exact discrepancy between currentTarget and english:`,
    `  1. If currentTarget contains an extra transitional/speaker clause with an unclosed opening quote (e.g. "Khi ngày đó đến, Ta tin sẽ có một số người nói: “") that was omitted in english/chinese (common when prose is adapted into hymn lyrics), delete ONLY that extra transitional clause and unclosed quote mark while keeping any stanza number prefix (e.g. "2  ") and final period intact.`,
    `  2. If a quotation mark (${openQ} or ${closeQ}) was accidentally omitted or duplicated compared to english, restore balanced quotes matching english.`,
    `  3. If a standalone quote starts with a lowercase letter right after ": ${openQ}" while english starts with uppercase, capitalize that first letter if no words are missing.`,
    `- Set explanationZh in concise Simplified Chinese clearly quoting what was deleted or adjusted so a human editor can verify immediately.`,
  ].join("\n");

  const batch = flagged.slice(0, 12);
  const userPrompt = JSON.stringify(
    batch.map((r) => ({
      id: `r_${r.rowIndex}`,
      semantic: r.semantic,
      chinese: r.chinese,
      english: r.english,
      currentTarget: r.targetAfter,
      warningReason: r.comment,
    })),
    null,
    2,
  );

  try {
    const repairCallMsg = `检测到 ${batch.length} 处引号/边界异常，正在对照英文执行 AI 自动纠偏...`;
    diagLog.info("AI 自检纠偏", repairCallMsg);
    opts.onLog?.("info", repairCallMsg);
    const resp = await runWithAbortAndHeartbeat(
      () =>
        runner<RepairFlaggedResponse>({
          model: opts.model,
          rotation: opts.rotation,
          systemInstruction,
          userPrompt,
          jsonSchema: REPAIR_FLAGGED_SCHEMA,
        }),
      {
        signal: opts.signal,
        waitLabel: `${opts.model} 自检纠偏响应`,
        onHeartbeat: (_sec, hbMsg) => {
          opts.onLog?.("info", hbMsg);
        },
      },
    );

    let repairedCount = 0;
    const countCh = (s: string, ch: string) => [...s].filter((c) => c === ch).length;

    for (const row of batch) {
      const hit = resp?.items?.find((it) => it.id === `r_${row.rowIndex}`);
      const candidate = hit?.correctedTarget?.trim() ?? "";
      const explanation = hit?.explanationZh?.trim() ?? "";
      if (!candidate || !explanation) continue;

      // Safety guard: ensure candidate preserves existing text (allowing deletion of up to ~140 chars of omitted transitional clause)
      const normOld = normMatchKey(row.targetAfter);
      const normNew = normMatchKey(candidate);
      const minAllowedLen = Math.min(Math.floor(normOld.length * 0.65), Math.max(10, normOld.length - 140));
      if (!normNew || normNew.length < minAllowedLen || normNew.length > normOld.length * 1.15) {
        continue;
      }

      // Ensure quotes are now balanced when distinct open/close quotes are used
      if (openQ && closeQ && openQ !== closeQ && openQ.length === 1 && closeQ.length === 1) {
        if (countCh(candidate, openQ) !== countCh(candidate, closeQ)) {
          continue;
        }
      }

      const oldText = row.targetAfter;
      row.targetAfter = candidate;
      if (row.semantic === "hymn_lyrics" || row.semantic === "dialogue" || row.semantic === "god_words") {
        row.targetRuns = rebuildRunsForRepairedRow(row.semantic, candidate, result.langName);
      } else if (row.targetRuns && row.targetRuns.length === 1) {
        row.targetRuns[0].text = candidate;
      } else if (row.targetRuns && row.targetRuns.length > 1) {
        // Splice single-span edit directly into existing styled targetRuns so mixed_god_words never loses blue/bold formatting
        const joinedOld = row.targetRuns.map((r) => r.text).join("");
        let pre = 0;
        while (pre < joinedOld.length && pre < candidate.length && joinedOld[pre] === candidate[pre]) pre += 1;
        let suf = 0;
        while (
          suf < joinedOld.length - pre &&
          suf < candidate.length - pre &&
          joinedOld[joinedOld.length - 1 - suf] === candidate[candidate.length - 1 - suf]
        ) {
          suf += 1;
        }
        const delStart = pre;
        const delEnd = joinedOld.length - suf;
        const replacementMid = candidate.slice(pre, candidate.length - suf);
        const nextRuns: DocxRun[] = [];
        let offset = 0;
        let inserted = false;
        for (const r of row.targetRuns) {
          const rStart = offset;
          const rEnd = offset + r.text.length;
          offset = rEnd;
          if (rEnd <= delStart || rStart >= delEnd) {
            if (!inserted && rStart >= delStart) {
              if (replacementMid) nextRuns.push({ ...r, text: replacementMid });
              inserted = true;
            }
            nextRuns.push({ ...r });
          } else {
            const keepLeft = delStart > rStart ? r.text.slice(0, delStart - rStart) : "";
            const keepRight = delEnd < rEnd ? r.text.slice(delEnd - rStart) : "";
            const mergedText = `${keepLeft}${!inserted ? replacementMid : ""}${keepRight}`;
            inserted = true;
            if (mergedText) nextRuns.push({ ...r, text: mergedText });
          }
        }
        if (!inserted && replacementMid && nextRuns.length > 0) {
          nextRuns[nextRuns.length - 1].text += replacementMid;
        }
        if (nextRuns.map((r) => r.text).join("").trim() === candidate.trim()) {
          row.targetRuns = nextRuns;
        } else {
          row.targetAfter = oldText;
          continue;
        }
      }

      // Remove the superseded raw self-check error and replace with clear AI correction human-review note & Word comment
      const stripRawAudit = (s?: string) =>
        (s || "")
          .split("；")
          .filter((part) => !/自检提醒：(?:左右双引号数量不闭合|引文开头为小写字母)/.test(part))
          .filter(Boolean)
          .join("；");

      const cleanedNote = stripRawAudit(row.note);
      const cleanedComment = stripRawAudit(row.comment);
      const aiNote = `AI 已对照英文自动纠正（需人工检查）：${explanation}`;
      const aiComment = `AI 自动纠正说明：${explanation}（已对照英文自动修正，请人工检查确认）`;

      row.status = "warning";
      row.note = cleanedNote ? `${cleanedNote}；${aiNote}` : aiNote;
      row.comment = cleanedComment ? `${cleanedComment}；${aiComment}` : aiComment;
      repairedCount += 1;
    }

    if (repairedCount > 0) {
      let matchedCount = 0;
      let warningCount = 0;
      let missingCount = 0;
      let skippedCount = 0;
      let commentCount = 0;
      for (const r of result.rows) {
        if (r.status === "matched") matchedCount += 1;
        else if (r.status === "warning") warningCount += 1;
        else if (r.status === "missing") missingCount += 1;
        else if (r.status === "skipped") skippedCount += 1;
        if (r.comment?.trim()) commentCount += 1;
      }
      result.stats = {
        totalRows: result.rows.length,
        matchedCount,
        warningCount,
        missingCount,
        skippedCount,
        commentCount,
      };
      diagLog.info("AI 自检纠偏", `已对照英文自动修复 ${repairedCount} 处引号/过渡语差异，并生成人工复核批注`);
    }
    return repairedCount;
  } catch (err) {
    if (opts.signal?.aborted || (err instanceof Error && err.message === "任务已手动停止")) {
      throw new Error("任务已手动停止");
    }
    const warnMsg = `AI 自动纠偏未执行（保留原自检提醒供人工核对）：${err instanceof Error ? err.message : String(err)}`;
    diagLog.warn("AI 自检纠偏", warnMsg);
    opts.onLog?.("warn", warnMsg);
    return 0;
  }
}
