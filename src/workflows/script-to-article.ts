import { stripLeadingHymnNumber } from "../catalog/citation-parsers";
import type { LanguageCatalog } from "../catalog/catalog-types";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
  resolveSpecialRuleProfile,
} from "../catalog/special-rules";
import {
  type DocxCellSemantic,
  type DocxRun,
  type DocxStyledSegment,
  classifyDocxRow,
  extractStyledSegmentsFromRow,
} from "../docx/docx-model";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import { normalizeBlockInnerQuotes, stripOuterDoubleQuotes } from "../engine/punctuation";
import { findArticleInCatalog, normMatchKey } from "../engine/text-matcher";
import type { PunctuationRule } from "../types/domain";
import {
  alignParagraphToScriptRows,
  applyArticleTypographyRules,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  getSafePeriodChar,
  isRtlLanguage,
  joinTargetParts,
  localizeBibleCitationFallback,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnTitleInCatalog,
  resolveStandalone12DotEllipsis,
} from "./shared-helpers";
import type {
  ScriptToArticleInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

const NO_SPACE_LANGS = new Set(["ja", "zh", "km", "my"]);

const LOCAL_GOD_SAYS_PREFIX: Record<string, { almighty: string; god: string; jesus: string }> = {
  en: { almighty: "Almighty God says:", god: "God says:", jesus: "The Lord Jesus says:" },
  vi: { almighty: "Đức Chúa Trời Toàn Năng phán:", god: "Đức Chúa Trời phán:", jesus: "Chúa Giê-su phán:" },
  es: { almighty: "Dios Todopoderoso dice:", god: "Dios dice:", jesus: "El Señor Jesús dice:" },
  pt: { almighty: "Deus Todo-Poderoso diz:", god: "Deus diz:", jesus: "O Senhor Jesus diz:" },
  fr: { almighty: "Dieu Tout-Puissant dit :", god: "Dieu dit :", jesus: "Le Seigneur Jésus dit :" },
  it: { almighty: "Dio Onnipotente dice:", god: "Dio dice:", jesus: "Il Signore Gesù dice:" },
  ru: { almighty: "Всемогущий Бог говорит:", god: "Бог говорит:", jesus: "Господь Иисус говорит:" },
  uk: { almighty: "Всемогутній Бог каже:", god: "Бог каже:", jesus: "Господь Ісус каже:" },
  pl: { almighty: "Bóg Wszechmogący mówi:", god: "Bóg mówi:", jesus: "Pan Jezus mówi:" },
  de: { almighty: "Der Allmächtige Gott sagt:", god: "Gott sagt:", jesus: "Der Herr Jesus sagt:" },
  nl: { almighty: "Almachtige God zegt:", god: "God zegt:", jesus: "De Heer Jezus zegt:" },
  ro: { almighty: "Dumnezeu Atotputernic spune:", god: "Dumnezeu spune:", jesus: "Domnul Isus spune:" },
  hu: { almighty: "A Mindenható Isten így szól:", god: "Isten így szól:", jesus: "Az Úr Jézus így szól:" },
  sk: { almighty: "Všemohúci Boh hovorí:", god: "Boh hovorí:", jesus: "Pán Ježiš hovorí:" },
  hr: { almighty: "Svemogući Bog kaže:", god: "Bog kaže:", jesus: "Gospodin Isus kaže:" },
  sr: { almighty: "Свемогући Бог каже:", god: "Бог каже:", jesus: "Господ Исус каже:" },
  bg: { almighty: "Всемогъщият Бог казва:", god: "Бог казва:", jesus: "Господ Исус казва:" },
  el: { almighty: "Ο Παντοδύναμος Θεός λέει:", god: "Ο Θεός λέει:", jesus: "Ο Κύριος Ιησούς λέει:" },
  id: { almighty: "Tuhan Yang Mahakuasa berfirman:", god: "Tuhan berfirman:", jesus: "Tuhan Yesus berfirman:" },
  tl: { almighty: "Sabi ng Makapangyarihang Diyos:", god: "Sabi ng Diyos:", jesus: "Sabi ng Panginoong Jesus:" },
  ko: {
    almighty: "전능하신 하나님께서 말씀하셨습니다.",
    god: "하나님께서 말씀하셨습니다.",
    jesus: "주 예수님께서 말씀하셨습니다.",
  },
  ja: { almighty: "全能神は言われた。", god: "神は言われた。", jesus: "主イエスは言われた。" },
  th: { almighty: "พระเจ้าผู้ทรงมหิทธิฤทธิ์ตรัสว่า", god: "พระเจ้าตรัสว่า", jesus: "พระเยซูเจ้าตรัสว่า" },
  hy: { almighty: "Ամենակարող Աստված ասում է.", god: "Աստված ասում է.", jesus: "Տեր Հիսուսն ասում է." },
  lo: {
    almighty: "ພຣະເຈົ້າອົງຊົງລິດທານຸພາບສູງສຸດຊົງກ່າວວ່າ:",
    god: "ພຣະເຈົ້າຊົງກ່າວວ່າ:",
    jesus: "ອົງພຣະເຢຊູເຈົ້າຊົງກ່າວວ່າ:",
  },
};

function extractEpisodeNumberPrefix(zhTitle: string, enTitle: string): { zhPrefix: string; enPrefix: string } {
  const mZh = /^(\d{1,4})[\s　.]+/.exec((zhTitle || "").trim());
  const mEn = /^(\d{1,4})[.\s]+/.exec((enTitle || "").trim());
  return {
    zhPrefix: mZh ? mZh[1] : "",
    enPrefix: mEn ? `${mEn[1]}. ` : mZh ? `${mZh[1]}. ` : "",
  };
}

function resolveGodSaysOpeningPrefix(
  zhPrefix: string,
  enPrefix: string,
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
  hasCitation = true,
): string {
  const cleanZh = (zhPrefix || "").trim();
  const cleanEn = (enPrefix || "").trim();
  const openQ =
    !hasCitation && rule.noCitationDoubleOpen ? rule.noCitationDoubleOpen : rule.doubleOpen;

  // 1. Exact lookup against catalog.commonFixedTerms (populated from 特殊摘自 rows 45-55 or 新常用语)
  const bareZhSpeaker = cleanZh.replace(/[“"«„「『\s]+$/u, "").replace(/[：:]$/u, "").trim();
  const bareEnSpeaker = cleanEn.replace(/[“"«„"'\s]+$/u, "").replace(/[,:：]$/u, "").trim().toLowerCase();

  let exactSpeaker = "";
  if (catalog && (bareZhSpeaker || bareEnSpeaker)) {
    exactSpeaker =
      (bareZhSpeaker &&
        (catalog.commonFixedTerms.get(`${bareZhSpeaker}：`) ||
          catalog.commonFixedTerms.get(`${bareZhSpeaker}:`) ||
          catalog.commonFixedTerms.get(bareZhSpeaker))) ||
      (bareEnSpeaker &&
        (catalog.commonFixedTerms.get(`${bareEnSpeaker},`) ||
          catalog.commonFixedTerms.get(`${bareEnSpeaker}:`) ||
          catalog.commonFixedTerms.get(bareEnSpeaker))) ||
      "";
  }

  const hasAlmighty = /全能神说|全能神的话/.test(cleanZh) || /almighty god says/i.test(cleanEn);
  const hasGod = !hasAlmighty && (/神说|神的话/.test(cleanZh) || /\bgod says|\bgod said|\bgod's words say/i.test(cleanEn));
  const hasJesus = /主耶稣说/.test(cleanZh) || /lord jesus says|lord jesus said/i.test(cleanEn);

  if (!exactSpeaker && !hasAlmighty && !hasGod && !hasJesus) {
    return openQ;
  }

  const localSet = LOCAL_GOD_SAYS_PREFIX[rule.langCode] ?? LOCAL_GOD_SAYS_PREFIX.en;
  let speaker = exactSpeaker;
  if (!speaker) {
    if (hasAlmighty) {
      speaker = catalog?.godSaysText?.trim() || localSet.almighty;
    } else if (hasJesus) {
      speaker = catalog?.commonFixedTerms.get("主耶稣说：")?.trim() || localSet.jesus;
    } else {
      speaker =
        catalog?.commonFixedTerms.get("神说：")?.trim() ||
        catalog?.commonFixedTerms.get("神说")?.trim() ||
        localSet.god;
    }
  }

  speaker = speaker.trim();
  if (rule.langCode === "ko") {
    speaker = speaker
      .replace(/전능하신\s*하나님이\s*말씀하셨다\.?$/, "전능하신 하나님께서 말씀하셨습니다.")
      .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\.?$/, "하나님께서 말씀하셨습니다.")
      .replace(/주\s*예수님이\s*말씀하셨다\.?$/, "주 예수님께서 말씀하셨습니다.");
  }
  if (openQ.endsWith(" ")) {
    // e.g. French "« "
    return `${speaker} ${openQ}`;
  }
  if (NO_SPACE_LANGS.has(rule.langCode)) {
    return `${speaker}${openQ}`;
  }
  return `${speaker} ${openQ}`;
}

function collectKnownSpeakerPrefixes(
  catalog: LanguageCatalog | undefined,
  rule: PunctuationRule,
): string[] {
  const localSet = LOCAL_GOD_SAYS_PREFIX[rule.langCode] ?? LOCAL_GOD_SAYS_PREFIX.en;
  return [
    catalog?.godSaysText || "",
    catalog?.commonFixedTerms.get("神说：") || "",
    catalog?.commonFixedTerms.get("主耶稣说：") || "",
    localSet.almighty,
    localSet.god,
    localSet.jesus,
  ].filter(Boolean);
}

function stripLeadingPrefixAndQuotes(text: string, extraPrefixes: string[] = []): string {
  let s = (text || "").trim();
  for (const ep of extraPrefixes) {
    const cleanEp = (ep || "").trim();
    if (cleanEp && s.startsWith(cleanEp)) {
      s = s.slice(cleanEp.length).trim();
      break;
    }
  }
  s = s
    .replace(
      /^(?:(?:全能神说|神说|主耶稣说|耶和华说|Almighty God says|God says|The Lord Jesus says|Jehovah says)\s*[:：]\s*|(?:Ամենակարող\s+Աստված|Աստված|Տեր\s+Հիսուսն?)\s+ասում\s+է\s*[.։:]\s*|(?:전능하신\s*하나님(?:께서|이)|하나님(?:께서|이)|주\s*예수님(?:께서|이))\s*말씀하셨(?:습니다|다)\.?\s*)/iu,
      "",
    )
    .trim();
  s = stripOuterDoubleQuotes(s).trim();
  return s;
}

const EMBEDDED_NONBOLD_IN_QUOTE_RE =
  /([’'‘»”"]\s*)([（(][^()（）\n]{2,35}?\d+\s*[,:：]\s*\d+[^()（）\n]*[)）])|([?？!！]\s*)([（(][^()（）\d\n]{1,24}[)）])/gu;

function buildGodWordsRunsFromParts(
  openingPrefix: string,
  bodyText: string,
  closingText: string,
  citeText: string,
  trailingAfterCite: string,
  font: string,
  bodyHalfPt: number,
  citationHalfPt: number,
): DocxRun[] {
  const runs: DocxRun[] = [];
  if (openingPrefix) {
    runs.push({ text: openingPrefix, color: "0000FF", bold: false, szHalfPt: bodyHalfPt, font });
  }
  if (bodyText) {
    let pos = 0;
    for (const m of bodyText.matchAll(EMBEDDED_NONBOLD_IN_QUOTE_RE)) {
      const isBibRef = Boolean(m[2]);
      const lead = isBibRef ? m[1] : m[3];
      const spanTxt = isBibRef ? m[2] : m[4];
      const refStart = (m.index ?? 0) + lead.length;
      const refEnd = refStart + spanTxt.length;
      if (refStart > pos) {
        runs.push({ text: bodyText.slice(pos, refStart), color: "0000FF", bold: true, szHalfPt: bodyHalfPt, font });
      }
      runs.push({
        text: spanTxt,
        color: "0000FF",
        bold: false,
        szHalfPt: isBibRef ? citationHalfPt : bodyHalfPt,
        font,
      });
      pos = refEnd;
    }
    if (pos < bodyText.length) {
      runs.push({ text: bodyText.slice(pos), color: "0000FF", bold: true, szHalfPt: bodyHalfPt, font });
    }
  }
  if (closingText) {
    runs.push({ text: closingText, color: "0000FF", bold: false, szHalfPt: bodyHalfPt, font });
  }
  if (citeText) {
    runs.push({ text: citeText, color: "0000FF", bold: false, szHalfPt: citationHalfPt, font });
  }
  if (trailingAfterCite) {
    runs.push({ text: trailingAfterCite, color: "0000FF", bold: false, szHalfPt: bodyHalfPt, font });
  }
  return runs;
}

const QUOTED_PHRASE_RE =
  /(?:“[^”\n]{1,140}”|"[^"\n]{1,140}"|«\s*[^»\n]{1,140}\s*»|„[^“”\n]{1,140}[“”]|「[^」\n]{1,140}」|『[^』\n]{1,140}』)/g;

function buildNarrationRunsWithBlueIdioms(
  targetText: string,
  blueIdiomCount: number,
  enNarrationText: string,
  enBlueIdiomTexts: string[],
  font: string,
  bodyHalfPt: number,
): DocxRun[] {
  if (!targetText) return [];
  if (blueIdiomCount <= 0) {
    return [{ text: targetText, bold: false, szHalfPt: bodyHalfPt, font }];
  }

  const targetMatches = [...targetText.matchAll(QUOTED_PHRASE_RE)];
  if (targetMatches.length === 0) {
    return [{ text: targetText, bold: false, szHalfPt: bodyHalfPt, font }];
  }

  // Decide which quoted spans in targetText correspond to blue idioms
  const enQuotes = [...(enNarrationText || "").matchAll(QUOTED_PHRASE_RE)].map((m) => m[0]);
  const blueIndices = new Set<number>();

  if (enQuotes.length === targetMatches.length && enBlueIdiomTexts.length > 0) {
    enQuotes.forEach((eq, qi) => {
      const kEq = normMatchKey(eq);
      if (enBlueIdiomTexts.some((bt) => normMatchKey(bt).includes(kEq) || kEq.includes(normMatchKey(bt)))) {
        blueIndices.add(qi);
      }
    });
  }

  if (blueIndices.size === 0) {
    for (let k = 0; k < Math.min(blueIdiomCount, targetMatches.length); k += 1) {
      blueIndices.add(k);
    }
  }

  const runs: DocxRun[] = [];
  let pos = 0;
  targetMatches.forEach((m, qi) => {
    const start = m.index ?? 0;
    const end = start + m[0].length;
    if (start > pos) {
      runs.push({ text: targetText.slice(pos, start), bold: false, szHalfPt: bodyHalfPt, font });
    }
    if (blueIndices.has(qi)) {
      runs.push({
        text: m[0],
        color: "0000FF",
        bold: false,
        szHalfPt: bodyHalfPt,
        font,
      });
    } else {
      runs.push({ text: m[0], bold: false, szHalfPt: bodyHalfPt, font });
    }
    pos = end;
  });
  if (pos < targetText.length) {
    runs.push({ text: targetText.slice(pos), bold: false, szHalfPt: bodyHalfPt, font });
  }
  return runs;
}

function buildHymnLyricsRuns(
  text: string,
  font: string,
  bodyHalfPt: number,
): DocxRun[] {
  if (!text) return [];
  const numM = /^([0-9०-९၀-၉០-៩]+[\s\u3000]+)([\s\S]+)$/.exec(text);
  if (numM) {
    return [
      { text: numM[1], color: "0000FF", bold: false, szHalfPt: bodyHalfPt, font },
      { text: numM[2], color: "0000FF", bold: true, szHalfPt: bodyHalfPt, font },
    ];
  }
  return [{ text, color: "0000FF", bold: true, szHalfPt: bodyHalfPt, font }];
}

function findScriptGodWordsOverride(
  bodyZh: string,
  bodyEn: string,
  allScriptRows: ExtendedScriptRow[],
  approxCursor: number,
  rule: PunctuationRule,
  hasCloudSingleArticles = false,
): { hasTranslation: boolean; text: string; scannedEndCursor: number } {
  const normBodyZh = normMatchKey(bodyZh);
  const normBodyEn = normMatchKey(bodyEn);
  if (!normBodyZh && !normBodyEn) {
    return { hasTranslation: false, text: "", scannedEndCursor: approxCursor };
  }

  const from = Math.max(0, approxCursor);
  const to = Math.min(allScriptRows.length, approxCursor + 35);
  const matchedTranslations: string[] = [];
  let matchedZhLen = 0;
  let lastIdx = approxCursor;
  let consecutiveNonMatchingDialogue = 0;
  let sawUntranslatedGodRow = false;

  for (let i = from; i < to; i += 1) {
    const r = allScriptRows[i];
    const rawZhTrim = (r.chinese || "").trim();
    const rawEnTrim = (r.english || "").trim();
    // Stop immediately on any citation row so post-citation narrator reflections are NEVER scanned!
    if (
      /^(?:——|—|–|─|-|\()?\s*《(?:话|神)|^(?:—|–|-|\()?\s*(?:from\s+)?The Word,\s*Vol\./i.test(
        `${rawZhTrim}\n${rawEnTrim}`,
      )
    ) {
      lastIdx = Math.max(lastIdx, i + 1);
      break;
    }

    const rZh = normMatchKey(rawZhTrim);
    const rEn = normMatchKey(rawEnTrim);
    // Require BOTH head AND tail of the script row to appear inside bodyZh/bodyEn (rejecting narrator lines that merely quote a 10-char proverb!)
    const hitZh =
      rZh.length >= 5 &&
      normBodyZh.includes(rZh.slice(0, Math.min(10, rZh.length))) &&
      normBodyZh.includes(rZh.slice(-Math.min(8, rZh.length)));
    const hitEn =
      rEn.length >= 8 &&
      normBodyEn.includes(rEn.slice(0, Math.min(14, rEn.length))) &&
      normBodyEn.includes(rEn.slice(-Math.min(12, rEn.length)));
    const tgt = (r.targetLanguage || "").trim();
    const isTranslatedLine = Boolean(tgt && !/no need to translate|不用翻|无需翻译/i.test(tgt));

    if (hitZh || hitEn) {
      consecutiveNonMatchingDialogue = 0;
      lastIdx = Math.max(lastIdx, i + 1);
      if (isTranslatedLine) {
        matchedTranslations.push(tgt);
        matchedZhLen += rZh.length;
      } else {
        sawUntranslatedGodRow = true;
      }
    } else if (isTranslatedLine && (rZh.length >= 4 || rEn.length >= 6)) {
      // Once God's words rows were already seen (even untranslated), the very first translated narration row ends the quote!
      consecutiveNonMatchingDialogue += 1;
      if (sawUntranslatedGodRow || consecutiveNonMatchingDialogue >= 2 || matchedTranslations.length > 0) {
        break;
      }
    }
  }

  // If cloud single-articles are loaded, never override a long passage with a tiny partial fragment (< 55% of quote length)
  if (hasCloudSingleArticles && normBodyZh.length >= 30 && matchedZhLen < normBodyZh.length * 0.55) {
    return {
      hasTranslation: false,
      text: "",
      scannedEndCursor: lastIdx,
    };
  }

  return {
    hasTranslation: matchedTranslations.length > 0,
    text: joinTargetParts(matchedTranslations, rule),
    scannedEndCursor: lastIdx,
  };
}

interface NarrationAlignGroup {
  kind: "narration_group";
  zhText: string;
  enText: string;
  blueIdiomCount: number;
  enBlueIdioms: string[];
}

interface GodBlockGroup {
  kind: "god_words_block";
  seg: DocxStyledSegment;
}

type AlignedSegmentUnit = NarrationAlignGroup | GodBlockGroup;

function groupSegmentsForAlignment(segments: DocxStyledSegment[]): AlignedSegmentUnit[] {
  const units: AlignedSegmentUnit[] = [];
  let curNarZh = "";
  let curNarEn = "";
  let curBlueCount = 0;
  let curEnBlue: string[] = [];

  const flushNar = () => {
    if (curNarZh.trim() || curNarEn.trim()) {
      units.push({
        kind: "narration_group",
        zhText: curNarZh.trim(),
        enText: curNarEn.trim(),
        blueIdiomCount: curBlueCount,
        enBlueIdioms: curEnBlue,
      });
    }
    curNarZh = "";
    curNarEn = "";
    curBlueCount = 0;
    curEnBlue = [];
  };

  for (const seg of segments) {
    if (seg.kind === "god_words_block") {
      flushNar();
      units.push({ kind: "god_words_block", seg });
    } else if (seg.kind === "citation") {
      // Standalone inline citation inside cell
      flushNar();
      units.push({
        kind: "god_words_block",
        seg: {
          kind: "god_words_block",
          zhText: seg.zhText,
          prefixZh: "",
          bodyZh: "",
          closingZh: "",
          citationZh: seg.citationZh ?? seg.zhText,
        },
      });
    } else {
      curNarZh += seg.zhText;
      if (seg.enText && seg.kind === "dialogue" && !curNarEn) {
        curNarEn = seg.enText;
      }
      if (seg.kind === "blue_idiom") {
        const quoteCountInSpan = (seg.zhText.match(QUOTED_PHRASE_RE) || []).length;
        curBlueCount += Math.max(1, quoteCountInSpan);
        if (seg.enText) curEnBlue.push(seg.enText);
      }
    }
  }
  flushNar();
  return units;
}

function appendSpaceIfNeeded(runs: DocxRun[], noSpaceLang: boolean): void {
  if (noSpaceLang || runs.length === 0) return;
  const last = runs[runs.length - 1];
  if (!last.text || /[\s“"«„]$/.test(last.text)) return;
  last.text += " ";
}

function mergeAdjacentRuns(runs: DocxRun[]): DocxRun[] {
  const merged: DocxRun[] = [];
  for (const r of runs) {
    if (!r.text) continue;
    const prev = merged[merged.length - 1];
    if (
      prev &&
      prev.color === r.color &&
      Boolean(prev.bold) === Boolean(r.bold) &&
      Boolean(prev.italic) === Boolean(r.italic) &&
      prev.szHalfPt === r.szHalfPt &&
      prev.font === r.font
    ) {
      prev.text += r.text;
    } else {
      merged.push({ ...r });
    }
  }
  return merged;
}

export function runScriptToArticle(input: ScriptToArticleInput): WorkflowRunResult {
  const { langName, rule, templateDocx, scriptDoc, catalog, specialProfiles = [], dropEnglishColumn } = input;
  const allScriptRows = scriptDoc.rows;
  const typo = getLanguageTypographySpec(langName || rule.langCode);
  const noSpaceLang = NO_SPACE_LANGS.has(rule.langCode);
  const previewRows: WorkflowRowPreview[] = [];
  let cursor = 0;

  for (let i = 0; i < templateDocx.rows.length; i += 1) {
    const row = templateDocx.rows[i];
    const zh = row.cells[0]?.text ?? "";
    const en = row.cells[1]?.text ?? "";
    const semantic: DocxCellSemantic = classifyDocxRow(row);
    const nextRow = templateDocx.rows[i + 1];
    const prevSemantic = i > 0 ? classifyDocxRow(templateDocx.rows[i - 1]) : "dialogue";

    if (!zh.trim() && !en.trim()) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: "",
        note: "空行保留",
      });
      continue;
    }

    if (semantic === "ellipsis") {
      const targetAfter = resolveStandalone12DotEllipsis(rule);
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "matched",
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter,
        targetRuns: [
          {
            text: targetAfter,
            color: "0000FF",
            bold: false,
            szHalfPt: typo.bodyHalfPt,
            font: typo.fontFamily,
          },
        ],
        note: "省略号分隔行",
      });
      continue;
    }

    if (semantic === "title") {
      const { enPrefix } = extractEpisodeNumberPrefix(zh, en);
      const cleanTitleZh = zh.replace(/^\d{1,4}[\s　.]+/, "").trim();
      const cleanTitleEn = en.replace(/^\d{1,4}[.\s]+/, "").trim();
      const { span, nextCursor } = alignParagraphToScriptRows(cleanTitleZh, cleanTitleEn, allScriptRows, cursor, {
        minStartScore: 0.45,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      let targetTitle = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
      if (targetTitle && enPrefix && !/^\d/.test(targetTitle)) {
        targetTitle = `${enPrefix}${targetTitle}`;
      }
      targetTitle = applyLanguageSpecialCleanup(targetTitle, rule.langCode, { isTitle: true });
      const titleIsBlue = Boolean(row.cells[1]?.hasBlue || row.cells[0]?.hasBlue);
      previewRows.push({
        rowIndex: i,
        semantic,
        status: targetTitle ? "matched" : "missing",
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: targetTitle,
        targetRuns: targetTitle
          ? [
              {
                text: targetTitle,
                ...(titleIsBlue ? { color: "0000FF" } : {}),
                bold: true,
                szHalfPt: typo.titleHalfPt,
                font: typo.fontFamily,
              },
            ]
          : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note: targetTitle ? "标题已对齐剧本" : "未在剧本中找到标题译文",
        ...(targetTitle ? {} : { comment: "未匹配到标题外文，请人工核对" }),
      });
      continue;
    }

    if (semantic === "author") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.65,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      const targetAuthor = applyLanguageSpecialCleanup(
        joinTargetParts(
          span.rows.map((r) => r.targetLanguage).filter((t) => !/^no need to translate/i.test(t)),
          rule,
        ),
        rule.langCode,
        { isAuthor: true },
      );
      previewRows.push({
        rowIndex: i,
        semantic,
        status: targetAuthor ? "matched" : "warning",
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: targetAuthor,
        targetRuns: targetAuthor
          ? [
              {
                text: targetAuthor,
                bold: false,
                szHalfPt: typo.authorHalfPt,
                font: typo.fontFamily,
              },
            ]
          : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note: targetAuthor ? "作者/地区行已对齐" : "剧本未包含作者行译文，请按本语种惯例补充",
        ...(targetAuthor ? {} : { comment: "剧本缺作者行外文译文，请补充（如 By ...）" }),
      });
      continue;
    }

    if (semantic === "citation") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.6,
      });
      if (span.rows.length > 0) cursor = nextCursor;

      const isAfterLyrics =
        prevSemantic === "god_words" ||
        prevSemantic === "hymn_lyrics" ||
        prevSemantic === "ellipsis" ||
        /^(?:——|—|–|─|-)/.test(zh.trim());
      const scriptCite = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
      const converted = formatArticleCitation(
        zh || en,
        prevSemantic,
        catalog,
        rule,
        isAfterLyrics,
      );

      let finalCite = converted;
      let status: WorkflowRowPreview["status"] = "matched";
      let note = isAfterLyrics ? "诗歌/独立摘自（破折号版）" : "文章摘自（括号版）";
      let comment: string | undefined;

      if (!catalog && scriptCite) {
        finalCite = formatArticleCitation(scriptCite, prevSemantic, undefined, rule, isAfterLyrics);
        status = "warning";
        note = "离线模式：已将剧本摘自转为文章格式，建议加载云端总表复核";
      } else if (!catalog && /[\u4e00-\u9fa5]/.test(finalCite)) {
        status = "warning";
        note = "离线模式：剧本无摘自译文，需加载云端摘自表替换";
        comment = "请加载云端摘自表替换该段外文摘自";
      } else if (catalog && finalCite === (zh || en).trim()) {
        finalCite = scriptCite || converted;
        status = "warning";
        note = "摘自表未精准命中，暂保留底稿/剧本内容";
        comment = "云端摘自表未命中该篇目，请核对摘自格式";
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status,
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: finalCite,
        targetRuns: finalCite
          ? [
              {
                text: finalCite,
                color: "0000FF",
                bold: false,
                szHalfPt: typo.citationHalfPt,
                font: typo.fontFamily,
              },
            ]
          : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note,
        ...(comment ? { comment } : {}),
      });
      continue;
    }

    if (semantic === "hymn_title") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.6,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      const scriptTitle = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
      const cleanZhHymn = normMatchKey(stripLeadingHymnNumber(zh));
      const cleanEnHymn = normMatchKey(stripLeadingHymnNumber(en));
      const hymnMatch = catalog
        ? catalog.hymns.find(
            (h) =>
              (cleanZhHymn && normMatchKey(stripLeadingHymnNumber(h.zhTitle)) === cleanZhHymn) ||
              (cleanEnHymn && normMatchKey(stripLeadingHymnNumber(h.enTitle)) === cleanEnHymn),
          )
        : undefined;
      const catTitle = hymnMatch?.targetTitle?.trim() ?? "";
      const cleanScriptTitle = stripLeadingHymnNumber(scriptTitle);

      const finalTitle = catTitle || cleanScriptTitle || scriptTitle;
      let status: WorkflowRowPreview["status"] = finalTitle ? "matched" : "warning";
      let note = catTitle
        ? "诗歌标题已从诗歌目录定稿匹配"
        : scriptTitle
          ? "诗歌标题已从剧本对齐"
          : "离线模式：待从云端诗歌目录提取歌名";
      let comment: string | undefined;

      if (catTitle && cleanScriptTitle && normMatchKey(cleanScriptTitle) !== normMatchKey(catTitle)) {
        status = "warning";
        note = `已采用诗歌目录定稿歌名（剧本原为：${scriptTitle}）`;
        comment = `剧本歌名与诗歌目录不一致（剧本原为：${scriptTitle}），已替换为目录定稿歌名请复核`;
      } else if (!finalTitle) {
        status = "warning";
        comment = "未找到诗歌标题外文，请加载云端诗歌目录或从诗歌本补充";
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status,
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: finalTitle,
        targetRuns: finalTitle
          ? [
              {
                text: finalTitle,
                color: "0000FF",
                bold: true,
                szHalfPt: typo.bodyHalfPt,
                font: typo.fontFamily,
              },
            ]
          : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note,
        ...(comment ? { comment } : {}),
      });
      continue;
    }

    if (semantic === "hymn_lyrics") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.6,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      const scriptLyrics = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);

      // Determine whether this hymn block is an experience hymn (《跟随羔羊唱新歌》) vs God's words hymn (《话・...》)
      let followingCiteBlob = "";
      for (let hk = i + 1; hk < Math.min(templateDocx.rows.length, i + 12); hk += 1) {
        const hkSem = classifyDocxRow(templateDocx.rows[hk]);
        if (hkSem === "hymn_lyrics" || hkSem === "ellipsis") continue;
        if (hkSem === "citation") {
          followingCiteBlob = `${templateDocx.rows[hk].cells[0]?.text ?? ""} ${templateDocx.rows[hk].cells[1]?.text ?? ""}`;
        }
        break;
      }
      const isExperienceHymn = /跟随羔羊唱新歌|Follow the Lamb and Sing New Songs/i.test(followingCiteBlob);

      let finalLyrics = "";
      let status: WorkflowRowPreview["status"] = "missing";
      let note = "";
      let comment: string | undefined;

      // Universal Hymn Rule:
      // 1) 神话诗歌 (God's words hymns): ALWAYS extract from single-article manuscripts (`articleDocsCache`) first!
      // 2) 经历诗歌 (Experience hymns): NEVER extract from old hymn books — use script translation (`scriptLyrics`) only!
      if (!isExperienceHymn && catalog && catalog.articleDocsCache.size > 0) {
        const stanzaNumM = /^(\d+)[\s\u3000]+([\s\S]+)$/.exec(zh.trim());
        const enBody = en.trim().replace(/^(?:\d+\s+|Chorus:\s*)/i, "");
        const zhBody = stanzaNumM ? stanzaNumM[2] : zh.trim().replace(/^伴唱[：:]\s*/, "");
        const godHit = lookupGodWordsInCatalog(
          zhBody,
          enBody,
          catalog,
          rule,
          specialProfiles,
          followingCiteBlob || undefined,
        );
        if (godHit.found && godHit.targetText) {
          let cleanBody = stripLeadingPrefixAndQuotes(godHit.targetText);
          const pChar = getSafePeriodChar(rule);
          if (pChar && /[。.]\s*[”"']?$/.test(zhBody.trim()) && /\p{L}$/u.test(cleanBody)) {
            cleanBody += pChar;
          }
          finalLyrics = stanzaNumM ? `${stanzaNumM[1]}  ${cleanBody}` : cleanBody;
          status = godHit.isTruncatedOrModified ? "warning" : "matched";
          note = `神话语诗歌：已从单篇神话库匹配 (${godHit.note})`;
          if (godHit.comment) comment = godHit.comment;
        }
      }

      if (!finalLyrics && scriptLyrics) {
        finalLyrics = scriptLyrics;
        status = "matched";
        note = isExperienceHymn
          ? "经历诗歌：已采用剧本译文（按规范不从旧诗歌本摘取）"
          : "已采用剧本表格诗歌歌词并规范数字序号";
      }

      if (finalLyrics) {
        finalLyrics = applyArticleTypographyRules(finalLyrics, rule, {
          isHymnLine: true,
          digitMap: catalog?.digitMap,
        });
      } else {
        status = "missing";
        note = isExperienceHymn
          ? "经历诗歌：剧本未含该段歌词译文（按规范不从诗歌本摘取）"
          : "神话语诗歌：待连接云端单篇神话库自动摘取";
        comment = isExperienceHymn
          ? "经历诗歌不从旧诗歌本摘取，请核对剧本歌词译文"
          : "神话语诗歌请连接云端单篇神话库自动摘取";
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status,
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: finalLyrics,
        targetRuns: finalLyrics ? buildHymnLyricsRuns(finalLyrics, typo.fontFamily, typo.bodyHalfPt) : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note,
        ...(comment ? { comment } : {}),
      });
      continue;
    }

    if (semantic === "bible") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.55,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      const scriptBible = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
      const libBible = catalog ? lookupBibleInCatalog(zh, en, catalog, specialProfiles) : null;
      const finalBible = applyLanguageSpecialCleanup(
        libBible?.found ? libBible.targetText : scriptBible,
        rule.langCode,
        { isBible: true },
      );
      const bibleComments = libBible?.comment
        ? [libBible.comment]
        : collectLanguageSpecialComments(`${finalBible} ${zh} ${en}`, rule.langCode, {
            isBible: true,
            customProfiles: specialProfiles,
          });
      previewRows.push({
        rowIndex: i,
        semantic,
        status: finalBible ? (libBible?.found && !libBible.fromOnlineBible ? "matched" : "warning") : "missing",
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: finalBible,
        targetRuns: finalBible
          ? [
              {
                text: finalBible,
                color: "0000FF",
                bold: false,
                szHalfPt: typo.bodyHalfPt,
                font: typo.fontFamily,
              },
            ]
          : undefined,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note: libBible?.found
          ? libBible.note
          : finalBible
            ? "离线模式：暂保留剧本经文，建议核对语种圣经库"
            : "圣经库未命中，请补充经文",
        ...(bibleComments.length > 0
          ? { comment: bibleComments.join("；") }
          : !libBible?.found
            ? { comment: "请核对本语种圣经库经文（注意基督教/天主教版本）" }
            : {}),
      });
      continue;
    }

    if (semantic === "mixed_god_words") {
      const rawSegments = extractStyledSegmentsFromRow(row);
      const units = groupSegmentsForAlignment(rawSegments);

      if (units.length > 0) {
        const allRuns: DocxRun[] = [];
        const allLines: string[] = [];
        const notes: string[] = [];
        const comments: string[] = [];
        let rowHasWarning = false;
        let rowHasMissingNarration = false;
        let matchedNarrationCount = 0;

        for (let ui = 0; ui < units.length; ui += 1) {
          const unit = units[ui];
          if (unit.kind === "narration_group") {
            // Strip leading comma/punctuation when English/target starts a fresh sentence after a citation
            const alignZh = unit.zhText.replace(/^[，,、\s]+/, "").trim() || unit.zhText;
            const alignEn = unit.enText.replace(/^[.,;\s]+/, "").trim() || unit.enText;
            const nextNarUnit = units
              .slice(ui + 1)
              .find((u): u is NarrationAlignGroup => u.kind === "narration_group");
            const nextAnchorForNar = nextNarUnit
              ? { zh: nextNarUnit.zhText, en: nextNarUnit.enText }
              : nextRow
                ? { zh: nextRow.cells[0]?.text ?? "", en: nextRow.cells[1]?.text ?? "" }
                : undefined;
            const { span, nextCursor } = alignParagraphToScriptRows(
              alignZh,
              alignEn,
              allScriptRows,
              cursor,
              { minStartScore: 0.32, nextAnchor: nextAnchorForNar },
            );
            if (span.rows.length > 0) {
              cursor = nextCursor;
              matchedNarrationCount += 1;
              allLines.push(...span.rows.map((r) => r.line || String(r.rowIndex)));
              const rawDialogue = joinTargetParts(
                span.rows.map((r) => r.targetLanguage),
                rule,
                span.rows.map((r) => r.english),
              );
              let cleaned = applyLanguageSpecialCleanup(rawDialogue, rule.langCode);

              // Reference English ending punctuation before an explicit "神说：" / "全能神说：" speaker intro:
              // If video script narration ended with ':' because there was no spoken "God says:" line,
              // while the written English/Chinese article ends that sentence with '.' / '。' before "God says:", convert trailing ':' -> '.' (e.g. Vietnamese #39)!
              const nextUnitAfterNar = units[ui + 1];
              const nextHasExplicitGodSays = Boolean(
                nextUnitAfterNar?.kind === "god_words_block" &&
                  /(?:全能神说|神说|主耶稣说|almighty god says|god says|lord jesus says)/i.test(
                    `${nextUnitAfterNar.seg.prefixZh || ""} ${nextUnitAfterNar.seg.prefixEn || ""}`,
                  ),
              );
              const srcNarEndsWithPeriod =
                /\.\s*$/.test((unit.enText || "").trim()) ||
                (!unit.enText && /。\s*$/.test((unit.zhText || "").trim()));
              if (nextHasExplicitGodSays && srcNarEndsWithPeriod && /[:：]\s*$/.test(cleaned)) {
                const pCh = getSafePeriodChar(rule);
                if (pCh) cleaned = cleaned.replace(/\s*[:：]\s*$/, pCh);
              }

              const segRuns = buildNarrationRunsWithBlueIdioms(
                cleaned,
                unit.blueIdiomCount,
                unit.enText,
                unit.enBlueIdioms,
                typo.fontFamily,
                typo.bodyHalfPt,
              );
              appendSpaceIfNeeded(allRuns, noSpaceLang);
              allRuns.push(...segRuns);
              const narComments = collectLanguageSpecialComments(cleaned, rule.langCode, {
                customProfiles: specialProfiles,
              });
              comments.push(...narComments);
            } else {
              rowHasMissingNarration = true;
              comments.push(`段落中「${alignZh.slice(0, 14)}…」未在剧本中对齐到译文`);
            }
          } else {
            // god_words_block
            const blk = unit.seg;
            const rawCiteCandidate = (blk.citationZh || blk.citationEn || "").trim();
            const isInlineBibleBlock = Boolean(
              rawCiteCandidate &&
                !/《话|《神|The Word|Follow the Lamb|跟随羔羊/i.test(rawCiteCandidate) &&
                /\d+\s*[,:：]\s*\d+/.test(rawCiteCandidate),
            );
            const isInlineBookTitle = Boolean(
              !rawCiteCandidate &&
                !isInlineBibleBlock &&
                (/^《[^》]+》$/.test((blk.zhText || blk.bodyZh || "").trim()) || blk.prefixZh?.includes("《")),
            );

            // Handle inline blue book/hymn title (e.g. Ukrainian #65 R6 `《应达到约伯和彼得的见证》：“...”`)
            // If the preceding aligned script narration already translated the quoted title right at the end of `allRuns`,
            // simply color that existing quoted title blue without emitting a duplicate `[待单篇库补齐神话]`!
            if (isInlineBookTitle) {
              if (allRuns.length > 0) {
                const lastRun = allRuns[allRuns.length - 1];
                const tailQuoteM = /(«[^»\n]{3,140}»|„[^“”\n]{3,140}[“”]|“[^”\n]{3,140}”|≪[^≫\n]{3,140}≫)(\s*[:：]?\s*)$/u.exec(
                  lastRun.text,
                );
                if (tailQuoteM && tailQuoteM.index !== undefined) {
                  const beforeQ = lastRun.text.slice(0, tailQuoteM.index);
                  const quotedTitle = tailQuoteM[1];
                  const afterQ = tailQuoteM[2];
                  allRuns.pop();
                  if (beforeQ) allRuns.push({ ...lastRun, text: beforeQ });
                  allRuns.push({ ...lastRun, text: quotedTitle, color: "0000FF" });
                  if (afterQ) allRuns.push({ ...lastRun, text: afterQ });
                  continue;
                }
              }
              const artHit = catalog
                ? findArticleInCatalog(catalog.articles, blk.zhText || "", blk.bodyZh || "", blk.bodyEn || "")
                : null;
              const hymHit =
                !artHit && catalog
                  ? lookupHymnTitleInCatalog(blk.bodyZh || blk.zhText || "", blk.bodyEn || "", catalog, rule)
                  : null;
              const matchedTitle = stripOuterDoubleQuotes(
                artHit?.targetTitle || (hymHit?.found ? hymHit.targetText : "") || "",
              ).trim();
              if (matchedTitle) {
                const openW = rule.langCode === "ko" ? "≪" : rule.doubleOpen;
                const closeW = rule.langCode === "ko" ? "≫" : rule.doubleClose;
                appendSpaceIfNeeded(allRuns, noSpaceLang);
                allRuns.push({
                  text: `${openW}${matchedTitle}${closeW}`,
                  color: "0000FF",
                  bold: false,
                  szHalfPt: typo.bodyHalfPt,
                  font: typo.fontFamily,
                });
              }
              continue;
            }

            // In Korean, `『...』` is ONLY for God's words with an inline citation; Bible verses & uncited God's words MUST use `“...”`!
            const useBoxedCitedQuote = Boolean(rawCiteCandidate && !(rule.langCode === "ko" && isInlineBibleBlock));
            const openingPrefix = resolveGodSaysOpeningPrefix(
              blk.prefixZh || "",
              blk.prefixEn || "",
              catalog,
              rule,
              useBoxedCitedQuote,
            );
            const scriptOverride = findScriptGodWordsOverride(
              blk.bodyZh || "",
              blk.bodyEn || "",
              allScriptRows,
              cursor,
              rule,
              Boolean(catalog && catalog.articleDocsCache.size > 0),
            );
            if (scriptOverride.scannedEndCursor > cursor) {
              cursor = scriptOverride.scannedEndCursor;
            }

            let godBodyText = "";
            let citeText = "";
            let needsCloudGod = false;
            let needsCloudCite = false;

            const knownPrefixes = collectKnownSpeakerPrefixes(catalog, rule);
            const forbidAutoTruncate = Boolean(
              resolveSpecialRuleProfile(rule.langCode, specialProfiles)?.forbidAutoTruncate,
            );
            const preferSingleArticleOverScript =
              forbidAutoTruncate &&
              !isInlineBibleBlock &&
              Boolean(catalog && catalog.articleDocsCache.size > 0);
            if (scriptOverride.hasTranslation && !preferSingleArticleOverScript) {
              godBodyText = stripLeadingPrefixAndQuotes(
                applyLanguageSpecialCleanup(scriptOverride.text, rule.langCode, { isGodWords: true }),
                knownPrefixes,
              );
              if (isInlineBibleBlock) {
                const bibRes = catalog
                  ? lookupBibleInCatalog(
                      `${blk.bodyZh || ""} ${blk.citationZh || ""}`.trim(),
                      `${blk.bodyEn || ""} ${blk.citationEn || ""}`.trim(),
                      catalog,
                      specialProfiles,
                    )
                  : null;
                citeText =
                  bibRes?.targetCitationRef ||
                  localizeBibleCitationFallback(blk.citationZh || blk.citationEn || "", rule.langCode);
                rowHasWarning = true;
                notes.push("检测到剧本含该段圣经经文（疑涉截取），已自动补充本语种章节出处");
                comments.push("此处圣经经文存在截取或微调，已补充本语种章节出处，请核对经文截取范围与书卷译名");
              } else {
                rowHasWarning = true;
                notes.push("检测到剧本含该段神的话/截取译文，已保留并标注批注");
                comments.push("剧本存在神话译文（疑涉半句截取或改动），请核对单篇原文及引号边界");
              }
            } else if (isInlineBibleBlock) {
              const fallbackLocalBibRef = localizeBibleCitationFallback(
                blk.citationZh || blk.citationEn || rawCiteCandidate,
                rule.langCode,
              );
              if (catalog) {
                const bibRes = lookupBibleInCatalog(
                  `${blk.bodyZh || ""} ${blk.citationZh || ""}`.trim(),
                  `${blk.bodyEn || ""} ${blk.citationEn || ""}`.trim(),
                  catalog,
                  specialProfiles,
                );
                if (bibRes.found && bibRes.targetText) {
                  godBodyText = stripLeadingPrefixAndQuotes(bibRes.targetText, knownPrefixes);
                  citeText = bibRes.targetCitationRef || fallbackLocalBibRef || blk.citationEn || "";
                  notes.push(bibRes.note);
                  if (bibRes.fromOnlineBible) rowHasWarning = true;
                  if (bibRes.comment) comments.push(bibRes.comment);
                } else {
                  godBodyText = "[待圣经库补齐经文]";
                  citeText = bibRes.targetCitationRef || fallbackLocalBibRef || `[待核对圣经章节: ${rawCiteCandidate}]`;
                  needsCloudGod = true;
                  rowHasWarning = true;
                  notes.push(bibRes.note);
                  if (bibRes.comment) comments.push(bibRes.comment);
                }
              } else {
                godBodyText = "[待圣经库补齐经文]";
                citeText = fallbackLocalBibRef || `[待替换圣经章节: ${rawCiteCandidate}]`;
                needsCloudGod = true;
                rowHasWarning = true;
              }
            } else if (catalog && (blk.bodyZh || blk.bodyEn)) {
              const libRes = lookupGodWordsInCatalog(
                blk.bodyZh || "",
                blk.bodyEn || "",
                catalog,
                rule,
                specialProfiles,
                rawCiteCandidate || undefined,
              );
              if (libRes.found) {
                godBodyText = stripLeadingPrefixAndQuotes(libRes.targetText, knownPrefixes);
                notes.push(libRes.note);
                if (libRes.isTruncatedOrModified) rowHasWarning = true;
                if (libRes.comment) comments.push(libRes.comment);
              } else if (scriptOverride.hasTranslation) {
                godBodyText = stripLeadingPrefixAndQuotes(
                  applyLanguageSpecialCleanup(scriptOverride.text, rule.langCode, { isGodWords: true }),
                  knownPrefixes,
                );
                rowHasWarning = true;
                notes.push("单篇库未命中，暂保留剧本神话译文并标注批注");
                comments.push("单篇库未命中此段，暂保留剧本译文，请核对单篇原文及引号边界");
              } else {
                godBodyText = "[待单篇库补齐神话]";
                needsCloudGod = true;
                rowHasWarning = true;
                notes.push(libRes.note);
                if (libRes.comment) comments.push(libRes.comment);
              }
            } else if (blk.bodyZh || blk.bodyEn) {
              godBodyText = "[待云端单篇补摘神话]";
              needsCloudGod = true;
              rowHasWarning = true;
            }

            if (!isInlineBibleBlock && (blk.citationZh || blk.citationEn)) {
              if (catalog) {
                const formatted = formatArticleCitation(
                  blk.citationZh || blk.citationEn || "",
                  "god_words",
                  catalog,
                  rule,
                  false,
                );
                if (formatted && !/[\u4e00-\u9fa5]/.test(formatted)) {
                  citeText = formatted;
                } else {
                  citeText = `[待核对摘自: ${(blk.citationZh || blk.citationEn || "").slice(0, 28)}]`;
                  needsCloudCite = true;
                  rowHasWarning = true;
                }
              } else {
                const rawC = blk.citationZh || blk.citationEn || "";
                citeText = `[待替换摘自: ${rawC.slice(0, 28)}${rawC.length > 28 ? "…" : ""}]`;
                needsCloudCite = true;
                rowHasWarning = true;
              }
            }

            if (needsCloudGod || needsCloudCite) {
              comments.push(
                isInlineBibleBlock
                  ? "混合段含圣经经文引用（剧本标记无需翻译），请加载云端圣经库自动补齐"
                  : "混合段含神的话/摘自（剧本标记无需翻译），请加载云端单篇库与摘自表自动补齐",
              );
            }

            const hasNextUnit = ui < units.length - 1;
            const nextUnit = units[ui + 1];
            const isConsecutiveCitedGodWords = Boolean(
              nextUnit?.kind === "god_words_block" ||
                (nextUnit?.kind === "narration_group" &&
                  /^[，,、;\s]*$/.test(nextUnit.zhText) &&
                  units[ui + 2]?.kind === "god_words_block"),
            );
            const hasQuoteBody = Boolean(godBodyText);
            const effectiveCloseQuote =
              !useBoxedCitedQuote && rule.noCitationDoubleClose ? rule.noCitationDoubleClose : rule.doubleClose;
            const closingQuote = hasQuoteBody ? effectiveCloseQuote : "";
            const sourceQuoteIsFullSentence = Boolean(
              /[。！？!?]\s*[”"']?$/.test((blk.bodyZh || "").trim()) ||
                /[.!?]\s*[”"']?$/.test((blk.bodyEn || "").trim()) ||
                (blk.trailingPunctEn && blk.trailingPunctEn.includes(".")) ||
                (blk.trailingPunctZh && /[。.]/.test(blk.trailingPunctZh)),
            );
            const hasPeriodTrailing = Boolean(sourceQuoteIsFullSentence || hasNextUnit);
            const periodChar = getSafePeriodChar(rule);
            const putPeriodInsideQuote =
              rule.periodInsideQuoteNotAfterCitation ||
              (!citeText &&
                (rule.periodMode === "inside" ||
                  (rule.periodMode === "sentence_inside_phrase_outside" && sourceQuoteIsFullSentence)));
            const needsPeriodAfter =
              !putPeriodInsideQuote &&
              !rule.periodInsideQuoteNotAfterCitation &&
              rule.periodMode !== "inside" &&
              (Boolean(citeText) || (rule.periodMode === "outside" && sourceQuoteIsFullSentence)) &&
              hasPeriodTrailing &&
              periodChar !== "";

            const escPeriodChar = periodChar ? periodChar.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : "";
            const trailingPeriodRe = escPeriodChar
              ? new RegExp(`(?<!\\.)(?:\\.|${escPeriodChar})\\s*$`)
              : /(?<!\.)\.\s*$/;

            if (hasQuoteBody && !godBodyText.startsWith("[待")) {
              const innerQuoteRule =
                rule.langCode === "ko" && !useBoxedCitedQuote
                  ? { ...rule, doubleOpen: "“", doubleClose: "”", singleOpen: "‘", singleClose: "’", preserveInnerQuotes: false }
                  : rule;
              godBodyText = (normalizeBlockInnerQuotes([godBodyText], innerQuoteRule)[0] ?? godBodyText).trim();
              godBodyText = applyLanguageSpecialCleanup(godBodyText, rule.langCode, { isGodWords: true }).trim();
              // Move declarative trailing period outside closing quote when period belongs outside or after citation
              if (!putPeriodInsideQuote && trailingPeriodRe.test(godBodyText)) {
                godBodyText = godBodyText.replace(trailingPeriodRe, "").trim();
              } else if (
                putPeriodInsideQuote &&
                periodChar &&
                sourceQuoteIsFullSentence &&
                !/[.!?。！？।។။։][”"»“'’）)]?$/.test(godBodyText)
              ) {
                godBodyText = `${godBodyText}${periodChar}`;
              }
            }

            if (citeText) {
              citeText = citeText.trim();
              if (needsPeriodAfter) {
                citeText = citeText.replace(trailingPeriodRe, "").trim();
              }
            }

            let closingRunText = closingQuote;
            let trailingAfterCite = "";
            if (citeText) {
              if (hasQuoteBody && !noSpaceLang && rule.langCode !== "ko") closingRunText += " ";
              if (needsPeriodAfter) trailingAfterCite = periodChar;
              // Korean consecutive God's words citations require a body-sized comma `, ` after `)` (e.g. `중에서), 『...』`)
              if (rule.langCode === "ko" && isConsecutiveCitedGodWords) {
                trailingAfterCite = ", ";
              } else if (hasNextUnit && !noSpaceLang) {
                trailingAfterCite += rule.langCode === "th" ? "  " : " ";
              }
            } else if (hasQuoteBody) {
              if (needsPeriodAfter && !/[.!?。！？।។။։]$/.test(godBodyText)) {
                closingRunText += periodChar;
              }
              if (hasNextUnit && !noSpaceLang) closingRunText += " ";
            }

            appendSpaceIfNeeded(allRuns, noSpaceLang);
            allRuns.push(
              ...buildGodWordsRunsFromParts(
                hasQuoteBody ? openingPrefix : "",
                godBodyText,
                closingRunText,
                citeText,
                trailingAfterCite,
                typo.fontFamily,
                typo.bodyHalfPt,
                typo.citationHalfPt,
              ),
            );
          }
        }

        const mergedRuns = mergeAdjacentRuns(allRuns);
        const combinedText = mergedRuns.map((r) => r.text).join("").trim();
        const uniqueComments = [...new Set(comments.filter(Boolean))];
        const uniqueNotes = [...new Set(notes.filter(Boolean))];

        const status: WorkflowRowPreview["status"] =
          rowHasMissingNarration && matchedNarrationCount === 0
            ? "missing"
            : rowHasWarning || rowHasMissingNarration
              ? "warning"
              : "matched";

        previewRows.push({
          rowIndex: i,
          semantic,
          status,
          chinese: zh,
          english: en,
          targetBefore: "",
          targetAfter: combinedText,
          targetRuns: mergedRuns,
          matchedScriptLines: allLines,
          note:
            uniqueNotes.join("；") ||
            (status === "matched"
              ? `混合段（叙述 + 神话 + 摘自）已分段精准对齐 ${allLines.length} 行`
              : `混合段人话已对齐 ${allLines.length} 行，待云端补摘神话/摘自`),
          ...(uniqueComments.length > 0 ? { comment: uniqueComments.join("；") } : {}),
        });
        continue;
      }
    }

    if (semantic === "god_words") {
      const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
        minStartScore: 0.55,
      });
      if (span.rows.length > 0) cursor = nextCursor;
      const scriptTarget = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);

      let finalTarget = scriptTarget;
      let status: WorkflowRowPreview["status"] = "matched";
      let note = "神的话段落";
      let comment: string | undefined;

      let hasFollowingStandaloneCite = false;
      for (let k = i + 1; k < templateDocx.rows.length; k += 1) {
        const kSem = classifyDocxRow(templateDocx.rows[k]);
        if (kSem === "god_words" || kSem === "ellipsis") continue;
        if (kSem === "citation") hasFollowingStandaloneCite = true;
        break;
      }
      const zhNoSpk = zh.trim().replace(/^(?:全能神说|神说|主耶稣说)[：:]\s*/, "");
      const enNoSpk = en.trim().replace(/^(?:Almighty God says|God says|The Lord Jesus says)\s*[:：,]\s*/i, "");
      const sourceHasOuterQuotes = /^[“"«„「『]/.test(zhNoSpk) || /^[“"«„"']/.test(enNoSpk);
      const omitStandaloneOuterQuotes =
        !sourceHasOuterQuotes || (rule.langCode === "ko" && hasFollowingStandaloneCite);

      if (catalog) {
        let nextCiteHint: string | undefined;
        for (let k = i + 1; k < templateDocx.rows.length; k += 1) {
          const kSem = classifyDocxRow(templateDocx.rows[k]);
          if (kSem === "god_words" || kSem === "ellipsis") continue;
          if (kSem === "citation") {
            nextCiteHint = `${templateDocx.rows[k].cells[0]?.text ?? ""} ${templateDocx.rows[k].cells[1]?.text ?? ""}`.trim() || undefined;
          }
          break;
        }
        const forbidAutoTruncate = Boolean(
          resolveSpecialRuleProfile(rule.langCode, specialProfiles)?.forbidAutoTruncate,
        );
        const libRes = lookupGodWordsInCatalog(zh, en, catalog, rule, specialProfiles, nextCiteHint);
        if (libRes.found && !libRes.isTruncatedOrModified) {
          finalTarget = libRes.targetText;
          note = libRes.note;
          if (libRes.comment) comment = libRes.comment;
        } else {
          finalTarget =
            forbidAutoTruncate && libRes.found && libRes.targetText
              ? libRes.targetText
              : scriptTarget || libRes.targetText;
          status = finalTarget ? "warning" : "missing";
          note = libRes.note;
          comment = libRes.comment;
        }
      } else {
        const hasNextCite = nextRow && classifyDocxRow(nextRow) === "citation";
        if (finalTarget) {
          finalTarget = omitStandaloneOuterQuotes
            ? applyLanguageSpecialCleanup(stripOuterDoubleQuotes(finalTarget), rule.langCode, { isGodWords: true })
            : applyArticleTypographyRules(finalTarget, rule, {
                isGodWords: true,
                hasCitationFollowing: hasNextCite,
              });
          status = "warning";
          note = "离线模式：已按剧本拼接并套用标点，建议加载单篇库复核";
        } else {
          status = "missing";
          note = "剧本未包含此段神的话，需云端单篇库补充";
          comment = "需从单篇神话库查找补齐该段神的话";
        }
      }

      if (finalTarget && omitStandaloneOuterQuotes && !finalTarget.startsWith("[待")) {
        finalTarget = stripOuterDoubleQuotes(finalTarget).trim();
        const pChar = rule.sentencePeriodChar ?? ".";
        if (
          pChar &&
          (/[。.]\s*[”"']?$/.test(zhNoSpk) || /\.\s*[”"']?$/.test(enNoSpk)) &&
          !/[.!?。！？।។။։][”"»“'’）)]?$/.test(finalTarget)
        ) {
          finalTarget = `${finalTarget}${pChar}`;
        }
      }

      let runs: DocxRun[] | undefined;
      if (finalTarget) {
        const mPrefix = /^([^“"«„「『]{1,50}?[:：]\s*[“"«„「『])([\s\S]+?)([”"»“」』][^\s]*)$/.exec(finalTarget);
        if (mPrefix) {
          runs = buildGodWordsRunsFromParts(
            mPrefix[1],
            mPrefix[2],
            mPrefix[3],
            "",
            "",
            typo.fontFamily,
            typo.bodyHalfPt,
            typo.citationHalfPt,
          );
        } else {
          runs = [
            {
              text: finalTarget,
              color: "0000FF",
              bold: true,
              szHalfPt: typo.bodyHalfPt,
              font: typo.fontFamily,
            },
          ];
        }
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status,
        chinese: zh,
        english: en,
        targetBefore: "",
        targetAfter: finalTarget,
        targetRuns: runs,
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note,
        ...(comment ? { comment } : {}),
      });
      continue;
    }

    // Standard dialogue / narration / speaker_heading paragraph
    const rowSegments = extractStyledSegmentsFromRow(row);
    const blueIdioms = rowSegments.filter((s) => s.kind === "blue_idiom");
    const blueIdiomQuoteCount = blueIdioms.reduce(
      (sum, s) => sum + Math.max(1, (s.zhText.match(QUOTED_PHRASE_RE) || []).length),
      0,
    );
    const { span, nextCursor } = alignParagraphToScriptRows(zh, en, allScriptRows, cursor, {
      minStartScore: 0.32,
      nextAnchor: nextRow ? { zh: nextRow.cells[0]?.text ?? "", en: nextRow.cells[1]?.text ?? "" } : undefined,
    });
    if (span.rows.length > 0) cursor = nextCursor;
    const targetDialogue = joinTargetParts(
      span.rows.map((r) => r.targetLanguage),
      rule,
      span.rows.map((r) => r.english),
    );
    const hasCitationInCatalog = catalog ? Boolean(findArticleInCatalog(catalog.articles, zh, zh, en)) : false;

    const cleanedDialogue = applyLanguageSpecialCleanup(targetDialogue, rule.langCode);
    const extraComments = collectLanguageSpecialComments(cleanedDialogue, rule.langCode, {
      customProfiles: specialProfiles,
    });
    const combinedComment = !cleanedDialogue
      ? "未对齐到剧本外文台词，请人工核对段落边界"
      : extraComments.join("；");

    const dialogueRuns = cleanedDialogue
      ? buildNarrationRunsWithBlueIdioms(
          cleanedDialogue,
          blueIdiomQuoteCount,
          en,
          blueIdioms.map((b) => b.enText || "").filter(Boolean),
          typo.fontFamily,
          typo.bodyHalfPt,
        )
      : undefined;

    previewRows.push({
      rowIndex: i,
      semantic,
      status: cleanedDialogue ? (extraComments.length > 0 ? "warning" : "matched") : "missing",
      chinese: zh,
      english: en,
      targetBefore: "",
      targetAfter: cleanedDialogue,
      targetRuns: dialogueRuns,
      matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
      note: cleanedDialogue
        ? `台词对齐 ${span.rows.length} 行 (${Math.round(span.confidence * 100)}%)${
            blueIdiomQuoteCount > 0 ? ` · 含 ${blueIdiomQuoteCount} 处蓝字俗语` : ""
          }`
        : hasCitationInCatalog
          ? "未对齐到剧本行"
          : "未在剧本中匹配到对应台词段落",
      ...(combinedComment ? { comment: combinedComment } : {}),
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "script-to-article",
      title: templateDocx.topParagraphs[0] || scriptDoc.title || "剧转文结果",
      langName,
      modeLabel: catalog ? "剧转文（云端单篇库已加载）" : "剧转文（本地离线对齐）",
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: templateDocx,
      sourceScript: scriptDoc,
      isRtl: isRtlLanguage(rule),
      ...(dropEnglishColumn ? { dropEnglishColumn: true } : {}),
    },
    rule,
  );
}
