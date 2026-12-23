import {
  inferHostGenderFromText,
  resolveSpeakerPreset,
  type SpeakerLabelPreset,
} from "../catalog/host-gender-presets";
import type { LanguageCatalog } from "../catalog/catalog-types";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import { classifyDocxRow, type DocxRun, isBlueColor } from "../docx/docx-model";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import { stripOuterDoubleQuotes } from "../engine/punctuation";
import { findRosterMatch, normMatchKey } from "../engine/text-matcher";
import {
  alignParagraphToScriptRows,
  applyArticleTypographyRules,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  isIgnorableScriptRow,
  isRtlLanguage,
  joinTargetParts,
} from "./shared-helpers";
import type { PunctuationRule } from "../types/domain";
import type {
  ReportKind,
  ReportToArticleInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

interface ReportSpeakerRole {
  role: "host" | "note" | "narration" | "speaker" | "none";
  zhTag: string;
  zhSpeakerName: string;
  enTag: string;
  enSpeakerName: string;
}

function detectReportSpeakerRole(zh: string, en: string): ReportSpeakerRole {
  const z = (zh || "").trim();
  const e = (en || "").trim();
  if (/^【(?:主持人|主播)】/.test(z) || /^Host:/i.test(e)) {
    return {
      role: "host",
      zhTag: /^【[^】]+】/.exec(z)?.[0] ?? "",
      zhSpeakerName: "",
      enTag: /^Host:\s*/i.exec(e)?.[0] ?? "",
      enSpeakerName: "Host",
    };
  }
  if (/^【说明】/.test(z) || /^\[NOTE\]/i.test(e)) {
    return {
      role: "note",
      zhTag: "【说明】",
      zhSpeakerName: "说明",
      enTag: "[NOTE]",
      enSpeakerName: "NOTE",
    };
  }
  if (/^【短片旁白】/.test(z) || /^Narration:/i.test(e)) {
    return {
      role: "narration",
      zhTag: "【短片旁白】",
      zhSpeakerName: "",
      enTag: /^Narration:\s*/i.exec(e)?.[0] ?? "",
      enSpeakerName: "",
    };
  }
  const zhTagM = /^【([^】]+)】/.exec(z);
  const enTagM = /^([\p{Lu}][\p{L}\s.'’-]{0,24}):/u.exec(e);
  if (zhTagM && enTagM) {
    return {
      role: "speaker",
      zhTag: zhTagM[0],
      zhSpeakerName: zhTagM[1].trim(),
      enTag: enTagM[0],
      enSpeakerName: enTagM[1].trim(),
    };
  }
  return { role: "none", zhTag: "", zhSpeakerName: "", enTag: "", enSpeakerName: "" };
}

interface ExtractedSpeakerInfo {
  targetName: string;
  fromNarrativeInference?: boolean;
}

function buildScriptSpeakerNameMap(
  scriptRows: ExtendedScriptRow[],
  catalog?: LanguageCatalog,
): Map<string, ExtractedSpeakerInfo> {
  const map = new Map<string, ExtractedSpeakerInfo>();
  const setIfAbsent = (key: string, info: ExtractedSpeakerInfo) => {
    const k = normMatchKey(key);
    if (k && info.targetName && !map.has(k)) {
      map.set(k, info);
    }
  };

  const GENERIC_NON_PERSON_CAPTION_RE =
    /^(?:host|caption|title|highlights|introduction|prayer|closing(?:\s+remarks)?|note|narration|part\s*\d*|europe|asia|africa|oceania|north\s+america|south\s+america|latin\s+america|dance|song|hymn|video|chorus)$/i;

  // Pass 1: Name-card Caption / bio-intro rows where English first line is 1-4 capitalized person name words (e.g. "Cocup", "Wilma Rubino")
  for (const r of scriptRows) {
    const ch = (r.character || "").trim();
    if (!/caption/i.test(ch)) continue;
    const enFirstLine = (r.english || "").split(/\r?\n/)[0].trim();
    const tgtFirstLine = (r.targetLanguage || "").split(/\r?\n/)[0].trim();
    const zhFirstLine = (r.chinese || "").split(/\r?\n/)[0].trim();
    if (!enFirstLine || !tgtFirstLine || GENERIC_NON_PERSON_CAPTION_RE.test(enFirstLine)) continue;

    const fullPersonM = /^([\p{Lu}][\p{L}'’-]{1,20})(?:\s+([\p{Lu}][\p{L}'’-]{1,22})){0,3}$/u.exec(enFirstLine);
    if (fullPersonM) {
      const enTokens = enFirstLine.split(/\s+/).filter(Boolean);
      // Guard 1-word captions: must also have a short Chinese name line (<= 10 chars, no sentence punctuation)
      if (enTokens.length === 1 && (!zhFirstLine || zhFirstLine.length > 10 || /[，。！？：；,.!?:;]/.test(zhFirstLine))) {
        continue;
      }
      const enFirst = fullPersonM[1];
      const cleanFullTgt = tgtFirstLine.replace(/[,،.:：!?"”«»()@]/g, "").trim();
      const tgtTokens = cleanFullTgt.split(/\s+/).filter(Boolean);
      if (tgtTokens.length >= 1 && tgtTokens.length <= 5) {
        const cleanFirstToken = tgtTokens[0];
        if (cleanFullTgt) {
          setIfAbsent(enFirstLine, { targetName: cleanFullTgt });
        }
        if (cleanFirstToken) {
          setIfAbsent(enFirst, { targetName: enTokens.length === 1 ? cleanFullTgt : cleanFirstToken });
        }
        if (zhFirstLine && zhFirstLine.length <= 14) {
          if (/[・·]/.test(zhFirstLine) || enTokens.length === 1) {
            setIfAbsent(zhFirstLine, { targetName: cleanFullTgt });
            const zhFirstPart = zhFirstLine.split(/[・·]/)[0]?.trim();
            if (zhFirstPart && cleanFirstToken) {
              setIfAbsent(zhFirstPart, { targetName: cleanFirstToken });
            }
          } else if (cleanFirstToken) {
            setIfAbsent(zhFirstLine, { targetName: cleanFirstToken });
          }
        }
      }
    }
  }

  // Pass 2: Honorific mentions in dialogue ("Brother X" / "Sister X" / "Dr. X") -> localized honorific ("الأخ X" / "الأخت X" / "الدكتورة X" / "Frère X" / "Sœur X")
  const enHonorificRe = /\b(?:Brother|Sister|Dr\.)\s+([\p{Lu}][\p{L}'’-]{1,18})\b/gu;
  const tgtHonorificRe =
    /(?:الأخ|الأخت|الدكتورة|الدكتور|الأستاذة|الأستاذ|Frère|Sœur|Hermano|Hermana|Irmão|Irmã|Bruder|Schwester|Anh|Chị)\s+([^\s.,!?:;،؛"”«»()]+)/gu;

  for (const r of scriptRows) {
    const enMatches = [...(r.english || "").matchAll(enHonorificRe)];
    if (enMatches.length === 0) continue;
    const tgtMatches = [...(r.targetLanguage || "").matchAll(tgtHonorificRe)];
    if (enMatches.length === tgtMatches.length) {
      for (let k = 0; k < enMatches.length; k += 1) {
        const enName = enMatches[k][1];
        const tgtName = tgtMatches[k][1].replace(/[,،.:：!?"”«»]/g, "");
        if (enName && tgtName) {
          setIfAbsent(enName, { targetName: tgtName });
        }
      }
    }
  }

  // Pass 3: Couple / persecution narrative intro patterns (e.g. "Christian couple Lu Shi and Wen Ying" -> "زوجين مسيحيين، لو شي ووين يينغ")
  for (const r of scriptRows.slice(0, 45)) {
    const coupleEn = /couple[,:]?\s*([\p{Lu}][\p{L}\s]{1,18}?)\s+and\s+([\p{Lu}][\p{L}\s]{1,18}?)(?:[,.;:]|\s+(?:were|was|are|who|in|from)\b|$)/u.exec(
      r.english || "",
    );
    if (coupleEn) {
      const arCouple = /(?:زوجين|الزوجين)[^،,:]*[،,:]?\s*([^،,.]+?)\s+و([^\s،,.]+(?:\s+[^\s،,.]+)?)/u.exec(
        r.targetLanguage || "",
      );
      if (arCouple) {
        setIfAbsent(coupleEn[1].trim(), {
          targetName: arCouple[1].trim(),
          fromNarrativeInference: true,
        });
        setIfAbsent(coupleEn[2].trim(), {
          targetName: arCouple[2].trim(),
          fromNarrativeInference: true,
        });
      }
    }
  }

  // Pass 4: Override with authoritative cloud roster entries when loaded
  if (catalog && catalog.rosterEntries.length > 0) {
    for (const entry of catalog.rosterEntries) {
      if (entry.targetText.trim()) {
        const clean = entry.targetText.split(/\r?\n/)[0].trim();
        if (entry.english) map.set(normMatchKey(entry.english), { targetName: clean });
        if (entry.chinese) map.set(normMatchKey(entry.chinese), { targetName: clean });
      }
    }
  }

  return map;
}

function resolveFixedSectionHeading(
  zh: string,
  en: string,
  preset: SpeakerLabelPreset,
): { heading: string; label: string; missingPreset?: boolean } | null {
  const z = (zh || "").trim();
  const e = (en || "").trim();
  if (/^重点提要[：:]?$/.test(z) || /^Highlights$/i.test(e)) {
    return preset.highlightsHeading
      ? { heading: preset.highlightsHeading, label: "已替换为标准重点提要标题" }
      : { heading: "", label: "报道筛选总表未配置「重点提要」译文，已留空", missingPreset: true };
  }
  if (/^(?:主播导语|主持人导语)[：:]?$/.test(z) || /^Introduction$/i.test(e)) {
    return preset.introHeading
      ? { heading: preset.introHeading, label: "已替换为标准主播导语标题" }
      : { heading: "", label: "报道筛选总表未配置「主播导语」译文，已留空", missingPreset: true };
  }
  if (/^(?:祷告|主祷文)[：:]?$/.test(z) || /^Prayer$/i.test(e)) {
    return preset.prayerHeading
      ? { heading: preset.prayerHeading, label: "已替换为标准祷告小标题" }
      : { heading: "", label: "报道筛选总表未配置「祷告」小标题译文，已留空", missingPreset: true };
  }
  if (/^(?:主播结语|主持人结语)[：:]?$/.test(z) || /^Closing Remarks$/i.test(e)) {
    return preset.closingHeading
      ? { heading: preset.closingHeading, label: "已替换为标准主播结语标题" }
      : { heading: "", label: "报道筛选总表未配置「主播结语」译文，已留空", missingPreset: true };
  }
  return null;
}

const LATIN_SCRIPT_LANG_RE = /^(?:en|es|pt|fr|it|de|nl|pl|ro|hu|sk|hr|id|tl|vi|sw|hmn)$/i;

function applyLocalizedSpeakerLabel(
  targetText: string,
  roleInfo: ReportSpeakerRole,
  reportKind: ReportKind,
  resolvedGender: "female" | "male",
  preset: SpeakerLabelPreset,
  speakerMap: Map<string, ExtractedSpeakerInfo>,
  langCode: string,
  catalog?: LanguageCatalog,
): { text: string; prefixRunText?: string; replacedNote?: string; inferredSpeakerName?: string } {
  let out = (targetText || "").trim();
  if (!out) return { text: out };

  if (roleInfo.role === "host") {
    const label =
      reportKind === "persecution"
        ? resolvedGender === "male"
          ? preset.persecutionHostMale || preset.hostMale
          : preset.persecutionHostFemale || preset.hostFemale
        : resolvedGender === "male"
          ? preset.hostMale
          : preset.hostFemale;
    if (/^Host:/i.test(out)) {
      const body = out.replace(/^Host:\s*/i, "").trim();
      return { text: `${label} ${body}`.trim(), prefixRunText: `${label} `, replacedNote: `Host → ${label}` };
    }
    const bareLabel = label.replace(/[:：]\s*$/, "");
    if (!out.startsWith(bareLabel)) {
      return {
        text: `${label} ${out}`.trim(),
        prefixRunText: `${label} `,
        replacedNote: `已补充主持人前缀 ${label}`,
      };
    }
    return { text: out, prefixRunText: `${label} ` };
  }

  if (roleInfo.role === "note") {
    // Collapse multi-line caption note and strip duplicate bare note word (e.g. "ملاحظة\nلأسباب..." -> "[ملاحظة] لأسباب...")
    out = out.replace(/\s*\r?\n\s*/g, " ").trim();
    const bareNoteWord = preset.noteTag.replace(/^[[(【]+|[\])】]+$/g, "").trim();
    if (/^\[NOTE\]/i.test(out)) {
      const body = out.replace(/^\[NOTE\]\s*/i, "").trim();
      return { text: `${preset.noteTag} ${body}`.trim(), prefixRunText: `${preset.noteTag} `, replacedNote: `[NOTE] → ${preset.noteTag}` };
    }
    if (bareNoteWord) {
      const dupRe = new RegExp(`^[\\[\\(【]?\\s*${bareNoteWord.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*[\\]\\)】:：]?\\s*`, "iu");
      if (dupRe.test(out)) {
        const body = out.replace(dupRe, "").trim();
        return {
          text: `${preset.noteTag} ${body}`.trim(),
          prefixRunText: `${preset.noteTag} `,
          replacedNote: `已规范说明前缀 ${preset.noteTag}`,
        };
      }
    }
    if (!out.startsWith("[") && !out.startsWith(preset.noteTag)) {
      return {
        text: `${preset.noteTag} ${out}`.trim(),
        prefixRunText: `${preset.noteTag} `,
        replacedNote: `已补充说明前缀 ${preset.noteTag}`,
      };
    }
    return { text: out, prefixRunText: `${preset.noteTag} ` };
  }

  if (roleInfo.role === "narration") {
    // Collapse caption line-breaks inside biographical voiceover narration
    out = out.replace(/\s*\r?\n\s*/g, " ").replace(/\s{2,}/g, " ").trim();
    if (roleInfo.enTag && preset.narrationTag && /^Narration:/i.test(out)) {
      const body = out.replace(/^Narration:\s*/i, "").trim();
      return {
        text: `${preset.narrationTag} ${body}`.trim(),
        prefixRunText: `${preset.narrationTag} `,
        replacedNote: `Narration → ${preset.narrationTag}`,
      };
    }
    return { text: out };
  }

  if (roleInfo.role === "speaker") {
    const rosterHit = catalog
      ? findRosterMatch(catalog.rosterEntries, roleInfo.zhSpeakerName, roleInfo.enSpeakerName, true)
      : null;
    const latinFallback: ExtractedSpeakerInfo | undefined =
      LATIN_SCRIPT_LANG_RE.test(langCode) &&
      /^[\p{Lu}][\p{L}\s.'’-]{1,28}$/u.test(roleInfo.enSpeakerName)
        ? { targetName: roleInfo.enSpeakerName }
        : undefined;
    const rosterInfo: ExtractedSpeakerInfo | undefined = rosterHit
      ? { targetName: rosterHit.targetText }
      : undefined;
    const mapHit: ExtractedSpeakerInfo | undefined =
      rosterInfo ??
      speakerMap.get(normMatchKey(roleInfo.enSpeakerName)) ??
      speakerMap.get(normMatchKey(roleInfo.zhSpeakerName)) ??
      latinFallback;
    if (mapHit?.targetName) {
      const cleanSpkName = mapHit.targetName.replace(/[:：]\s*$/, "").trim();
      const spkLabel = langCode === "fr" ? `${cleanSpkName} :` : `${cleanSpkName}:`;
      const escSpk = cleanSpkName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      if (!new RegExp(`^${escSpk}\\s*[:：]`, "iu").test(out)) {
        return {
          text: `${spkLabel} ${out}`.trim(),
          prefixRunText: `${spkLabel} `,
          replacedNote: `已补充人物前缀 ${spkLabel}`,
          ...(mapHit.fromNarrativeInference ? { inferredSpeakerName: mapHit.targetName } : {}),
        };
      }
      return { text: out, prefixRunText: `${spkLabel} ` };
    }
  }

  return { text: out };
}

function convertInlineReportCitationsAndBuildRuns(
  text: string,
  zhSource: string,
  enSource: string,
  rule: PunctuationRule,
  catalog: LanguageCatalog | undefined,
  prefixRunText: string | undefined,
  prefixIsBlue: boolean,
  bodySz: number,
  citeSz: number,
  font: string,
  isMixedScripture: boolean,
  rowIsBlueNonBoldLyric: boolean,
  periodOutsideCitation: boolean,
): { text: string; runs?: DocxRun[] } {
  let cleaned = text;
  const pChar = rule.sentencePeriodChar ?? ".";
  const isCjkTarget = /^(?:zh|ja|ko)/i.test(rule.langCode);

  // Collect ordered inline citations from base row (Chinese 《话...》 or English (The Word, Vol. ...))
  const sourceInlineCites: string[] = [];
  for (const m of (zhSource || "").matchAll(/《(?:话|跟随羔羊唱新歌)[^》]+》/g)) {
    sourceInlineCites.push(m[0]);
  }
  if (sourceInlineCites.length === 0) {
    for (const m of (enSource || "").matchAll(/\((?:from\s+)?(?:The Word,\s*Vol\.|Follow the Lamb)[^)]+\)/gi)) {
      sourceInlineCites.push(m[0]);
    }
  }
  let citeIdx = 0;
  const resolveBracketCite = (fallbackCiteBody: string): string => {
    const srcHint = sourceInlineCites[citeIdx] ?? sourceInlineCites[0] ?? "";
    citeIdx += 1;
    if (catalog && srcHint) {
      const fmt = formatArticleCitation(srcHint, "dialogue", catalog, rule, false).replace(/\.\s*$/, "").trim();
      if (fmt && !fmt.includes("[待") && (isCjkTarget || !/[\u4e00-\u9fa5《》]/.test(fmt))) {
        return fmt.startsWith("(") || fmt.startsWith("（") ? fmt : `(${fmt})`;
      }
    }
    const cleanBody = fallbackCiteBody.replace(/@|\/\//g, "").replace(/\.\s*$/, "").trim();
    return `(${cleanBody})`;
  };

  // 1. Convert trailing/inline Arabic subtitle citation `". من الكلمة، ...` -> `" (الكلمة، ...).`
  cleaned = cleaned.replace(
    /([!"”»])(\.?)\s+من\s+((?:الكلمة|اتبعوا الحمل)[^"\n]+?)(\.?)\s*$/u,
    (_m, closeQ: string, qDot: string, citeBody: string, tailDot: string) => {
      const hadPeriod = Boolean(qDot || tailDot || !/[!?！？]/.test(closeQ));
      const trailP = periodOutsideCitation && hadPeriod && pChar ? pChar : "";
      return `${closeQ} ${resolveBracketCite(citeBody)}${trailP}`;
    },
  );
  cleaned = cleaned.replace(
    /([!"”»])(\.?)\s+من\s+(الكلمة،\s*ج\.\s*\d+\.[^.!?\n]+?)\.\s+/gu,
    (_m, closeQ: string, _qDot: string, citeBody: string) =>
      `${closeQ} ${resolveBracketCite(citeBody)}${periodOutsideCitation && pChar ? pChar : ""} `,
  );

  // 2. Convert multilingual subtitle-"from" citations (Spanish "de La Palabra...", Thai "จาก พระวจนะฯ...", English "from The Word...", French "tiré de La Parole...", Italian "tratto da La Parola...", etc.)
  const SUBTITLE_FROM_CITE_RE =
    /(\.?)([”"»“』」])([.。]?)\s*(?:[—–-]\s*)?(?:de\s+(?=La\s+Palabra|Sigue\s+al\s+Cordero)|from\s+(?=The\s+Word|Follow\s+the\s+Lamb)|tiré\s+de\s+(?=La\s+Parole|Suivre\s+l[’']Agneau)|tratto\s+da\s+(?=La\s+Parola|Seguire\s+l[’']Agnello)|aus\s+(?=Das\s+Wort)|uit\s+(?=Het\s+Woord)|จาก\s*(?=พระวจนะ|ติดตามพระเมษโปดก)|trích\s+từ\s+(?=Lời)|mula\s+sa\s+(?=Ang\s+Salita)|dari\s+(?=Firman))([^\n“«"”»]+?)\s*$/gu;
  cleaned = cleaned.replace(
    SUBTITLE_FROM_CITE_RE,
    (_m, preDot: string, closeQ: string, postDot: string, rawCiteBody: string) => {
      const endsWithTailDot = /\.\s*$/.test(rawCiteBody);
      const hadPeriod = Boolean(preDot || postDot || endsWithTailDot || pChar);
      const bracketed = resolveBracketCite(rawCiteBody);
      const trailP =
        !rule.periodInsideQuoteNotAfterCitation && hadPeriod && pChar ? pChar : "";
      const keepInsideDot = rule.periodInsideQuoteNotAfterCitation && preDot ? preDot : "";
      return `${keepInsideDot}${closeQ} ${bracketed}${trailP}`;
    },
  );

  if (rowIsBlueNonBoldLyric) {
    return {
      text: cleaned,
      runs: [{ text: cleaned, color: "0000FF", bold: false, szHalfPt: bodySz, font }],
    };
  }

  if (!prefixRunText && !isMixedScripture) {
    return { text: cleaned };
  }

  const runs: DocxRun[] = [];
  let rest = cleaned;
  if (prefixRunText && rest.startsWith(prefixRunText)) {
    runs.push({
      text: prefixRunText,
      ...(prefixIsBlue ? { color: "0000FF" } : {}),
      bold: true,
      szHalfPt: bodySz,
      font,
    });
    rest = rest.slice(prefixRunText.length);
  }

  if (!isMixedScripture) {
    if (rest) {
      runs.push({ text: rest, bold: false, szHalfPt: bodySz, font });
    }
    return { text: cleaned, runs };
  }

  // Style quoted God's words + `(citation)` in blue bold + 21pt blue non-bold inside mixed report rows
  const quoteWithCiteRe = /("([^"]{12,})"|«([^»]{12,})»|“([^”]{12,})”)\s*(\([^()\n]{6,140}\)|\[[^[\]\n]{6,140}\])/gu;
  let pos = 0;
  let matchedAny = false;
  for (const m of rest.matchAll(quoteWithCiteRe)) {
    matchedAny = true;
    const start = m.index ?? 0;
    const fullQuote = m[1];
    const citePart = m[5];
    if (start > pos) {
      runs.push({ text: rest.slice(pos, start), bold: false, szHalfPt: bodySz, font });
    }
    const qOpen = fullQuote[0];
    const qClose = fullQuote[fullQuote.length - 1];
    const qInner = fullQuote.slice(1, -1);
    runs.push({ text: qOpen, color: "0000FF", bold: false, szHalfPt: bodySz, font });
    runs.push({ text: qInner, color: "0000FF", bold: true, szHalfPt: bodySz, font });
    runs.push({ text: `${qClose} `, color: "0000FF", bold: false, szHalfPt: bodySz, font });
    runs.push({ text: citePart, color: "0000FF", bold: false, szHalfPt: citeSz, font });
    let endIdx = start + m[0].length;
    if (rest[endIdx] === ".") {
      runs.push({ text: ".", color: "0000FF", bold: false, szHalfPt: bodySz, font });
      endIdx += 1;
    }
    pos = endIdx;
  }
  if (pos < rest.length) {
    runs.push({ text: rest.slice(pos), bold: false, szHalfPt: bodySz, font });
  }

  return { text: cleaned, runs: matchedAny || prefixRunText ? runs : undefined };
}

export function runReportToArticle(input: ReportToArticleInput): WorkflowRunResult {
  const {
    reportKind,
    langName,
    rule,
    hostGender,
    proxyVoiceMode = "none",
    zhEnDocx,
    scriptDoc,
    speakerPresets = [],
    catalog,
    specialProfiles = [],
  } = input;

  const scriptRows = scriptDoc.rows.filter((r) => !isIgnorableScriptRow(r));
  const preset = resolveSpeakerPreset(langName, speakerPresets);
  const typo = getLanguageTypographySpec(langName || rule.langCode);
  const speakerMap = buildScriptSpeakerNameMap(scriptRows, catalog);
  const commentedInferredNames = new Set<string>();

  const allTextForGender = scriptRows
    .slice(0, 20)
    .map((r) => `${r.character} ${r.chinese} ${r.english}`)
    .join(" ");
  const resolvedGender: "female" | "male" =
    hostGender === "auto" ? inferHostGenderFromText(allTextForGender) : hostGender;

  const previewRows: WorkflowRowPreview[] = [];
  let cursor = 0;

  for (let i = 0; i < zhEnDocx.rows.length; i += 1) {
    const row = zhEnDocx.rows[i];
    const zh = row.cells[0]?.text ?? "";
    const en = row.cells[1]?.text ?? "";
    const existingTarget = row.cells[2]?.text ?? "";
    const semantic = classifyDocxRow(row);
    const prevSem = i > 0 ? classifyDocxRow(zhEnDocx.rows[i - 1]) : "dialogue";
    const rowBodySz =
      semantic === "title"
        ? typo.titleHalfPt
        : semantic === "author"
          ? typo.authorHalfPt
          : typo.bodyHalfPt;

    // 1. Empty rows or internal editorial bookmark / Chinese-only outline rows (🔖 Part 1... or 欧洲 / 大洋洲 / 非洲 without English) -> skip without moving script cursor!
    if (!zh.trim() && !en.trim()) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note: "空行保留",
      });
      continue;
    }

    if (/^\s*🔖/u.test(zh) || /^\s*🔖/u.test(en) || (zh.trim() && !en.trim() && !existingTarget.trim())) {
      previewRows.push({
        rowIndex: i,
        semantic: "speaker_heading",
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: "",
        note: !en.trim() ? "仅中文内部大纲标注行（无英文），留空跳过" : "内部大纲书签行，留空跳过",
      });
      continue;
    }

    // 2. Ellipsis row -> match target language ellipsis (e.g. "..." in Arabic reports)
    if (semantic === "ellipsis") {
      const ellText = rule.ellipsis || "...";
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "matched",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: ellText,
        targetRuns: [
          {
            text: ellText,
            color: "0000FF",
            bold: Boolean(row.cells[0]?.hasBold),
            szHalfPt: rowBodySz,
            font: typo.fontFamily,
          },
        ],
        note: "省略号分隔行",
      });
      continue;
    }

    // 3. Fixed editorial section headings (重点提要 / 主播导语 / 祷告 / 主祷文 / 主播结语) -> resolve from preset without advancing cursor!
    const fixedHeading = resolveFixedSectionHeading(zh, en, preset);
    if (fixedHeading) {
      if (fixedHeading.missingPreset) {
        previewRows.push({
          rowIndex: i,
          semantic: "speaker_heading",
          status: "warning",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: "",
          note: fixedHeading.label,
          comment: `报道筛选总表未配置固定小标题「${zh.trim() || en.trim()}」的对应语种译文，已留空请人工补充`,
        });
        continue;
      }
      previewRows.push({
        rowIndex: i,
        semantic: "speaker_heading",
        status: "matched",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: fixedHeading.heading,
        targetRuns: [
          {
            text: fixedHeading.heading,
            ...(row.cells[0]?.hasBlue ? { color: "0000FF" } : {}),
            bold: true,
            szHalfPt: rowBodySz,
            font: typo.fontFamily,
          },
        ],
        note: fixedHeading.label,
      });
      continue;
    }

    const { span, nextCursor } = alignParagraphToScriptRows(zh, en, scriptRows, cursor);
    if (span.rows.length > 0) cursor = nextCursor;

    let assembled = joinTargetParts(
      span.rows.map((r) => r.targetLanguage),
      rule,
      span.rows.map((r) => r.english),
    );
    if (!assembled && existingTarget) {
      assembled = existingTarget;
    }

    if (!assembled) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: "",
        note: "报道剧本未匹配到此段外文",
        comment: "未在报道剧本中匹配到此段外文，请人工核对筛选列或分段",
      });
      continue;
    }

    const notes: string[] = [];
    let comment: string | undefined;
    let status: WorkflowRowPreview["status"] = "matched";

    // Speaker label replacement (Host female/male, [NOTE], named speaker like 【琳达】 / 【罗密欧】 / 【文英】)
    const roleInfo = detectReportSpeakerRole(zh, en);
    let prefixRunText: string | undefined;
    if (roleInfo.role !== "none") {
      const applied = applyLocalizedSpeakerLabel(
        assembled,
        roleInfo,
        reportKind,
        resolvedGender,
        preset,
        speakerMap,
        rule.langCode,
        catalog,
      );
      assembled = applied.text;
      prefixRunText = applied.prefixRunText;
      if (applied.replacedNote) notes.push(applied.replacedNote);
      if (applied.inferredSpeakerName && !commentedInferredNames.has(applied.inferredSpeakerName)) {
        commentedInferredNames.add(applied.inferredSpeakerName);
        status = "warning";
        comment = `人名「${applied.inferredSpeakerName}」已从剧本正文提取，请核对人名定稿库`;
      }
    }

    // Proxy-voice safety statement override
    const cleanZhTrim = zh.trim();
    if (
      proxyVoiceMode !== "none" &&
      cleanZhTrim.includes("为了保护受访人的安全") &&
      cleanZhTrim.includes("海外基督徒代讲")
    ) {
      const proxyMap =
        proxyVoiceMode === "female"
          ? preset.proxyStatementFemale
          : proxyVoiceMode === "male"
            ? preset.proxyStatementMale
            : preset.proxyStatementPlural;
      if (proxyMap) {
        assembled = proxyMap;
        notes.push(`已替换为标准代讲声明 (${proxyVoiceMode})`);
      }
    }

    // Dance heading normalization (e.g. "Dance: “...”" -> "الرقصات: "..."")
    if (/^Dance:/i.test(en.trim()) && preset.dancePrefix) {
      assembled = assembled.replace(/^رقصة\s*:/u, preset.dancePrefix);
    }

    const c0IsBlue = Boolean(row.cells[0]?.hasBlue);
    const c0IsBold = Boolean(row.cells[0]?.hasBold);
    const isBlueNonBoldLyric =
      c0IsBlue &&
      !c0IsBold &&
      semantic !== "citation" &&
      semantic !== "bible" &&
      roleInfo.role === "none";

    // Citation conversion (subtitle band -> article parentheses/dash/vol4)
    if (semantic === "citation") {
      const prevWasBlueLyric =
        i > 0 &&
        Boolean(zhEnDocx.rows[i - 1]?.cells[0]?.hasBlue) &&
        !zhEnDocx.rows[i - 1]?.cells[0]?.hasBold;
      const isAfterLyrics =
        prevSem === "hymn_lyrics" || prevSem === "ellipsis" || prevWasBlueLyric;
      const converted = formatArticleCitation(assembled, prevSem, catalog, rule, isAfterLyrics);
      if (converted && converted !== assembled) {
        assembled = converted;
        notes.push("已将字幕版摘自转为文章版");
      }
    } else if (semantic === "hymn_lyrics" || isBlueNonBoldLyric) {
      // Strip subtitle outer quotes around sung lines and restore stanza number (1  / 2  ) if present in ZH/EN
      let cleanLyric = stripOuterDoubleQuotes(assembled)
        .replace(/^["“«„]\s*/u, "")
        .replace(/\s*["”»“](\.)$/u, "$1")
        .trim();
      const stanzaM = /^(\d+)[\s\u3000]+/.exec(zh.trim()) || /^(\d+)\s{1,3}/.exec(en.trim());
      if (stanzaM && !/^\d+\s/.test(cleanLyric)) {
        cleanLyric = `${stanzaM[1]}  ${cleanLyric}`;
      }
      assembled = applyArticleTypographyRules(cleanLyric, rule, { isHymnLine: true });
      notes.push("已对齐诗歌歌词并清理字幕外引号");
    } else if (semantic === "god_words") {
      assembled = applyLanguageSpecialCleanup(assembled, rule.langCode, { isGodWords: true });
      notes.push("已对齐神的话段落并转换段尾摘自");
    } else {
      assembled = applyLanguageSpecialCleanup(assembled, rule.langCode, {
        isTitle: semantic === "title",
      });
      notes.push(`已对齐 ${span.rows.length} 行`);
    }

    const extraComments = collectLanguageSpecialComments(assembled, rule.langCode, {
      isBible: semantic === "bible",
      isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
      customProfiles: specialProfiles,
    });
    if (extraComments.length > 0) {
      status = "warning";
      comment = [comment, ...extraComments].filter(Boolean).join("；");
    }

    // Check genuine translator/editor Note column hints (excluding recording notes & historical diff columns)
    const manualHints = span.rows
      .map((r) => r.note)
      .filter((n) => n && !/不用录制|上一期|往期|重复|改前|分行|语气词/i.test(n));
    if (manualHints.length > 0 && reportKind !== "persecution") {
      status = "warning";
      const hintStr = [...new Set(manualHints)].slice(0, 2).join("；");
      notes.push(`剧本提示: ${hintStr}`);
      comment = [comment, `剧本备注提示：${hintStr}`].filter(Boolean).join("；");
    }

    const prefixIsBlue = Boolean(
      row.cells[1]?.paragraphs[0]?.runs[0] && isBlueColor(row.cells[1].paragraphs[0].runs[0].color),
    );
    const styled = convertInlineReportCitationsAndBuildRuns(
      assembled,
      zh,
      en,
      rule,
      catalog,
      prefixRunText,
      prefixIsBlue,
      rowBodySz,
      typo.citationHalfPt,
      typo.fontFamily,
      semantic === "mixed_god_words" || semantic === "god_words",
      isBlueNonBoldLyric,
      rule.periodMode === "outside" && !rule.periodInsideQuoteNotAfterCitation,
    );
    assembled = styled.text;
    const titleRuns: DocxRun[] | undefined =
      semantic === "title" && assembled
        ? [
            {
              text: assembled,
              ...(row.cells[1]?.hasBlue || row.cells[0]?.hasBlue ? { color: "0000FF" } : {}),
              bold: true,
              szHalfPt: typo.titleHalfPt,
              font: typo.fontFamily,
            },
          ]
        : undefined;

    previewRows.push({
      rowIndex: i,
      semantic,
      status,
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: assembled,
      ...(titleRuns ? { targetRuns: titleRuns } : styled.runs ? { targetRuns: styled.runs } : {}),
      matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
      note: notes.join(" · "),
      ...(comment ? { comment } : {}),
    });
  }

  const kindLabel =
    reportKind === "interview"
      ? "专访"
      : reportKind === "church_life"
        ? "教会生活"
        : "迫害报道";
  const genderLabel = resolvedGender === "male" ? "男主播" : "女主播";

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "report-to-article",
      title: zhEnDocx.topParagraphs[0] || scriptDoc.title || "报道转文结果",
      langName,
      modeLabel: `报道转文 · ${kindLabel}（${genderLabel}）`,
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: zhEnDocx,
      sourceScript: scriptDoc,
      isRtl: isRtlLanguage(rule),
    },
    rule,
  );
}
