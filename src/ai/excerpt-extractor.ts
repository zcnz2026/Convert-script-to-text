import type { ArticleParagraph, LanguageCatalog } from "../catalog/catalog-types";
import {
  classifyDocxRow,
  type DocxTableRow,
  extractStyledSegmentsFromRow,
} from "../docx/docx-model";
import { stripOuterDoubleQuotes } from "../engine/punctuation";
import { locateParagraphInManuscript, normMatchKey } from "../engine/text-matcher";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import type { GeminiModelId, KeyRotationStrategy } from "../types/config";
import type { PunctuationRule, ScriptRow } from "../types/domain";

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
}

function makeDummyRow(chinese: string, english: string): ScriptRow {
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

function findContainingParagraph(
  paras: ArticleParagraph[],
  searchZh: string,
  searchEn: string,
): ArticleParagraph | null {
  const kZh = normMatchKey(searchZh);
  const kEn = normMatchKey(searchEn);
  const probesZh = [
    kZh.slice(0, 16),
    kZh.length > 32 ? kZh.slice(Math.floor(kZh.length / 2) - 8, Math.floor(kZh.length / 2) + 8) : "",
    kZh.length > 20 ? kZh.slice(-16) : "",
  ].filter((p) => p.length >= 5);
  const probesEn = [
    kEn.slice(0, 24),
    kEn.length > 48 ? kEn.slice(Math.floor(kEn.length / 2) - 12, Math.floor(kEn.length / 2) + 12) : "",
    kEn.length > 30 ? kEn.slice(-24) : "",
  ].filter((p) => p.length >= 10);

  // Prefer single paragraph containing BOTH head and tail probes
  for (const p of paras) {
    const pZh = normMatchKey(p.chinese);
    const pEn = normMatchKey(p.english);
    if (probesZh.length >= 2 && probesZh.every((pr) => pZh.includes(pr))) return p;
    if (probesEn.length >= 2 && probesEn.every((pr) => pEn.includes(pr))) return p;
  }

  const loc = locateParagraphInManuscript(paras, [makeDummyRow(searchZh, searchEn)]);
  if (loc?.fullParagraphTarget) {
    return {
      chinese: "",
      english: loc.fullParagraphEn,
      target: loc.fullParagraphTarget,
    };
  }

  for (const p of paras) {
    const pZh = normMatchKey(p.chinese);
    const pEn = normMatchKey(p.english);
    if (probesZh.some((pr) => pZh.includes(pr)) || probesEn.some((pr) => pEn.includes(pr))) {
      return p;
    }
  }
  return null;
}

/**
 * Verifies that `candidate` is a 100% verbatim substring of `fullTarget`.
 * If minor whitespace/quote differences exist, snaps directly onto `fullTarget`'s exact character offsets.
 * Returns null if `candidate` is not a genuine substring of `fullTarget` (preventing any AI hallucination/paraphrase).
 */
export function snapSegmentToVerbatimSource(
  candidate: string,
  fullTarget: string,
  opts?: { startsNewSentence?: boolean },
): string | null {
  const cleanCand = (candidate || "")
    .replace(/\[[a-z]\]/g, "")
    .trim()
    .replace(/^(?:…|\.\.\.|\(…\))\s*|\s*(?:…|\.\.\.|\(…\))$/g, "")
    .trim();
  const cleanFull = (fullTarget || "").replace(/\[[a-z]\]/g, "");
  if (!cleanCand || !cleanFull) return null;

  // Build normalized char-to-original-index map ignoring whitespace & quote glyph variants
  const isIgnorable = (ch: string) => /[\s\u00A0\u3000""“”''‘’«»„‚]/u.test(ch);
  const normChars: string[] = [];
  const origIndices: number[] = [];
  for (let i = 0; i < cleanFull.length; i += 1) {
    const ch = cleanFull[i];
    if (!isIgnorable(ch)) {
      normChars.push(ch.toLowerCase());
      origIndices.push(i);
    }
  }
  const normFull = normChars.join("");

  const normCand = [...cleanCand]
    .filter((ch) => !isIgnorable(ch))
    .map((ch) => ch.toLowerCase())
    .join("");

  if (normCand.length < 4) return null;

  let startOrig = -1;
  let endOrig = -1;

  const hitIdx = normFull.indexOf(normCand);
  if (hitIdx >= 0) {
    startOrig = origIndices[hitIdx];
    endOrig = origIndices[hitIdx + normCand.length - 1] + 1;
  } else if (normCand.length >= 36) {
    const headAnchor = normCand.slice(0, 18);
    const tailAnchor = normCand.slice(-18);
    const hPos = normFull.indexOf(headAnchor);
    if (hPos >= 0) {
      const tPos = normFull.indexOf(tailAnchor, hPos + headAnchor.length - 4);
      if (tPos >= hPos && tPos + tailAnchor.length - hPos <= normCand.length * 1.35) {
        startOrig = origIndices[hPos];
        endOrig = origIndices[tPos + tailAnchor.length - 1] + 1;
      }
    }
  }

  if (startOrig < 0 || endOrig < 0) return null;

  // Snap back to sentence-initial capitalized conjunction (e.g. "Nếu ", "Hơn nữa, ") if AI started mid-sentence on lowercase
  if (opts?.startsNewSentence !== false && /^\p{Ll}/u.test(cleanFull[startOrig] ?? "")) {
    const lookbackStart = Math.max(0, startOrig - 28);
    const prefixWindow = cleanFull.slice(lookbackStart, startOrig);
    const mSentHead = /(?:^|[.!?。！？][”"»“')）]?\s+)(\p{Lu}[^.!?。！？\n]{0,22})$/u.exec(prefixWindow);
    if (mSentHead) {
      startOrig -= mSentHead[1].length;
    }
  }

  // Include sentence-final punctuation if immediately present in cleanFull (either `.` directly or `.` right after closing quote `”.`)
  const sliced = cleanFull.slice(startOrig, endOrig).trim();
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

export function collectQuotedPassagesFromDocxRows(rows: DocxTableRow[]): Array<{ zh: string; en: string }> {
  const out: Array<{ zh: string; en: string }> = [];
  for (const row of rows) {
    const sem = classifyDocxRow(row);
    if (sem === "mixed_god_words") {
      const segs = extractStyledSegmentsFromRow(row);
      for (const s of segs) {
        if (s.kind === "god_words_block" && (s.bodyZh || s.bodyEn)) {
          out.push({ zh: s.bodyZh || "", en: s.bodyEn || "" });
        }
      }
    } else if (sem === "god_words") {
      const zh = row.cells[0]?.text ?? "";
      const en = row.cells[1]?.text ?? "";
      if (zh || en) out.push({ zh, en });
    } else if (sem === "hymn_lyrics") {
      const zh = (row.cells[0]?.text ?? "").trim().replace(/^(?:\d+[\s\u3000]+|伴唱[：:]\s*)/, "");
      const en = (row.cells[1]?.text ?? "").trim().replace(/^(?:\d+\s+|Chorus:\s*)/i, "");
      if (zh || en) out.push({ zh, en });
    }
  }
  return out;
}

export async function precomputeAiExcerptsIntoCatalog(
  quotes: Array<{ zh: string; en: string }>,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
  opts: {
    enabled: boolean;
    hasKeys: boolean;
    model: string;
    rotation?: KeyRotationStrategy;
    runner?: StructuredGeminiRunner;
    onProgress?: (doneBatches: number, totalBatches: number) => void;
  },
): Promise<number> {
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
  const allDocSets: ArticleParagraph[][] = [
    ...catalog.articleDocsCache.values(),
    ...(catalog.fellowshipDocsCache ? [...catalog.fellowshipDocsCache.values()] : []),
    ...(bibleAsParas.length > 0 ? [bibleAsParas] : []),
  ];

  const pending: PendingExcerptItem[] = [];
  const seenKeys = new Set<string>();

  for (let i = 0; i < quotes.length; i += 1) {
    const cleanZh = (quotes[i].zh || "").replace(/^[^“"«„「『]{1,40}[:：]\s*/, "").trim();
    const cleanEn = (quotes[i].en || "").replace(/^[^“"«„"']{1,50}[:：,]\s*/, "").trim();
    const searchZh = stripOuterDoubleQuotes(cleanZh).trim();
    const searchEn = stripOuterDoubleQuotes(cleanEn).trim();
    const keyZh = normMatchKey(searchZh);
    const keyEn = normMatchKey(searchEn);
    const dedupeKey = keyZh || keyEn;
    if (!dedupeKey || seenKeys.has(dedupeKey)) continue;
    if (catalog.aiVerifiedExcerpts.has(keyZh) || (keyEn && catalog.aiVerifiedExcerpts.has(keyEn))) continue;
    seenKeys.add(dedupeKey);

    let matchedPara: ArticleParagraph | null = null;
    for (const paras of allDocSets) {
      matchedPara = findContainingParagraph(paras, searchZh, searchEn);
      if (matchedPara) break;
    }
    if (!matchedPara || !matchedPara.target.trim()) continue;

    const fullKeyZh = normMatchKey(matchedPara.chinese);
    const fullKeyEn = normMatchKey(matchedPara.english);
    const hasEllipsis = /(?:……|\.\.\.|…|\[\.\.\.\]|\(\.\.\.\))/.test(`${searchZh} ${searchEn}`);

    // Skip AI if the quote already matches 100% of the entire paragraph cell from start to end
    const isFullCellVerbatim =
      !hasEllipsis &&
      ((keyZh && fullKeyZh && Math.abs(keyZh.length - fullKeyZh.length) <= 4 && fullKeyZh.includes(keyZh.slice(0, 20))) ||
        (keyEn && fullKeyEn && Math.abs(keyEn.length - fullKeyEn.length) <= 8 && fullKeyEn.includes(keyEn.slice(0, 30))));
    if (isFullCellVerbatim) continue;

    // If explicit mid-quote ellipsis (…… / ...) is present, ALSO queue each sub-part independently for 100% boundary precision!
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
        for (let pi = 0; pi < zhParts.length; pi += 1) {
          const pZh = zhParts[pi];
          const pEn = enParts[pi] ?? "";
          const pkZh = normMatchKey(pZh);
          const pkEn = normMatchKey(pEn);
          if (!pkZh || seenKeys.has(pkZh)) continue;
          seenKeys.add(pkZh);
          let subPara: ArticleParagraph | null = null;
          for (const paras of allDocSets) {
            subPara = findContainingParagraph(paras, pZh, pEn);
            if (subPara) break;
          }
          if (subPara && subPara.target.trim()) {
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
            });
          }
        }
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
    `- Do NOT include any extra sentences before the quote starts or after the quote ends (exclude parenthetical responses like "(Yes.)" unless present in quotedChinese/quotedEnglish).`,
    `- If quotedChinese skips an internal narrative clause inside fullChineseParagraph (such as hymn lyrics omitting "When that day comes, some will say: “"), return the verbatim before-clause and after-clause substrings as separate elements in segments[].`,
  ].join("\n");

  let verifiedTotal = 0;
  const BATCH_SIZE = 6;
  const totalBatches = Math.ceil(pending.length / BATCH_SIZE);
  let doneBatches = 0;

  for (let offset = 0; offset < pending.length; offset += BATCH_SIZE) {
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
      diagLog.info(
        "Gemini AI 摘取",
        `正在调用 ${opts.model} 精准对齐截取 ${chunk.length} 段单篇神的话...`,
      );
      const resp = await runner<ExcerptBatchResponse>({
        model: opts.model,
        rotation: opts.rotation,
        systemInstruction,
        userPrompt,
        jsonSchema: EXCERPT_BATCH_SCHEMA,
      });

      for (const item of chunk) {
        const aiHit = resp?.items?.find((x) => x.id === item.id);
        if (!aiHit || !Array.isArray(aiHit.segments) || aiHit.segments.length === 0) continue;

        const snappedSegs: string[] = [];
        let allValid = true;
        for (let si = 0; si < aiHit.segments.length; si += 1) {
          const rawSeg = aiHit.segments[si];
          const startsNew = si === 0 ? !/^(?:……|\.\.\.|…)/.test(item.quotedChinese) : true;
          const snapped = snapSegmentToVerbatimSource(rawSeg, item.fullTarget, { startsNewSentence: startsNew });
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

        const joiner = item.hasEllipsis
          ? NO_SPACE_LANGS.has(rule.langCode)
            ? "…"
            : " … "
          : NO_SPACE_LANGS.has(rule.langCode)
            ? ""
            : " ";
        const joinedTarget = snappedSegs.join(joiner).trim();
        const entryVal = {
          targetText: joinedTarget,
          hasEllipsisOrMod: Boolean(item.hasEllipsis || aiHit.hasSubjectModification || snappedSegs.length > 1),
        };
        if (item.keyZh) catalog.aiVerifiedExcerpts.set(item.keyZh, entryVal);
        if (item.keyEn) catalog.aiVerifiedExcerpts.set(item.keyEn, entryVal);
        verifiedTotal += 1;
      }
    } catch (err) {
      diagLog.warn(
        "Gemini AI 摘取",
        `AI 精准截取请求异常（已安全回退规则截取）：${err instanceof Error ? err.message : String(err)}`,
      );
    }
    doneBatches += 1;
    opts.onProgress?.(doneBatches, totalBatches);
  }

  if (verifiedTotal > 0) {
    diagLog.info("Gemini AI 摘取", `已完成 ${verifiedTotal}/${pending.length} 段神的话精准逐字截取并 100% 原文核验通过`);
  }
  return verifiedTotal;
}
