import {
  inferHostGenderFromText,
  resolveSpeakerPreset,
  type SpeakerLabelPreset,
} from "../catalog/host-gender-presets";
import type { LanguageCatalog } from "../catalog/catalog-types";
import { stripEnglishPluralMarkers } from "../catalog/local-en-html-library";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import { classifyDocxRow, type DocxRun, isBlueColor } from "../docx/docx-model";
import type { ExtendedScriptRow, ParsedSheetTab } from "../docx/script-table-reader";
import { stripOuterDoubleQuotes } from "../engine/punctuation";
import { findRosterMatch, normMatchKey } from "../engine/text-matcher";
import {
  alignParagraphToScriptRows,
  applyArticleTypographyRules,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  getSafePeriodChar,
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

const NON_INTERVIEWEE_ZH_TAGS_RE =
  /^(?:记者|信件朗读|旁白|画外音|合唱|独唱|二重唱|字幕|解说|朗诵)$/;

function cleanScriptCharacterToPersonName(rawChar: string | undefined): string {
  if (!rawChar) return "";
  const cleaned = rawChar
    .split(/\r?\n|\//)[0]
    .replace(/\s*\([MFmf]\)\s*$/g, "")
    .replace(/\s*（[男女]）\s*$/g, "")
    .trim();
  if (!cleaned || /^(?:host|caption|subtitle|title|narration|voiceover|reporter|intro)\b/i.test(cleaned)) {
    return "";
  }
  return cleaned;
}

function detectReportSpeakerRole(
  zh: string,
  en: string,
  firstScriptCharacter?: string,
): ReportSpeakerRole {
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
  if (/^【短片(?:旁白)?】/.test(z) || /^(?:Narration|Short\s+Video):/i.test(e)) {
    return {
      role: "narration",
      zhTag: /^【[^】]+】/.exec(z)?.[0] ?? "【短片】",
      zhSpeakerName: "",
      enTag: /^(?:Narration|Short\s+Video):\s*/i.exec(e)?.[0] ?? "",
      enSpeakerName: "",
    };
  }
  const zhTagM = /^【([^】]+)】/.exec(z);
  const enTagM = /^([\p{Lu}][\p{L}\s.'’-]{0,42}):/u.exec(e);
  if (zhTagM && enTagM) {
    const cleanZhSpk = zhTagM[1].replace(/[（(][^）)]*[）)]/g, "").trim();
    return {
      role: "speaker",
      zhTag: zhTagM[0],
      zhSpeakerName: cleanZhSpk || zhTagM[1].trim(),
      enTag: enTagM[0],
      enSpeakerName: enTagM[1].trim(),
    };
  }
  if (enTagM && !/^Reporter$/i.test(enTagM[1].trim())) {
    return {
      role: "speaker",
      zhTag: "",
      zhSpeakerName: "",
      enTag: enTagM[0],
      enSpeakerName: enTagM[1].trim(),
    };
  }
  if (zhTagM) {
    const cleanZhSpk = zhTagM[1].replace(/[（(][^）)]*[）)]/g, "").trim();
    if (cleanZhSpk && !NON_INTERVIEWEE_ZH_TAGS_RE.test(cleanZhSpk)) {
      const recoveredEn = cleanScriptCharacterToPersonName(firstScriptCharacter);
      return {
        role: "speaker",
        zhTag: zhTagM[0],
        zhSpeakerName: cleanZhSpk,
        enTag: "",
        enSpeakerName: recoveredEn,
      };
    }
  }
  return { role: "none", zhTag: "", zhSpeakerName: "", enTag: "", enSpeakerName: "" };
}

interface ExtractedSpeakerInfo {
  targetName: string;
  fromNarrativeInference?: boolean;
}

function stripParentheticalPseudonym(s: string): string {
  return (s || "")
    .replace(/\s*[（(][^）)\n]{1,28}[）)]\s*/g, " ")
    .replace(/\s{2,}/g, " ")
    .trim();
}

function stripLeadingGreekDefiniteArticle(s: string, langCode: string): string {
  const trimmed = (s || "").trim();
  if (!trimmed) return "";
  if (langCode === "el" || /[\u0370-\u03FF]/.test(trimmed)) {
    return trimmed.replace(/^(?:Ο|Η|Το|Οι|Την|Τον|Της|Του)\s+(?=[\u0370-\u03FF])/u, "").trim();
  }
  return trimmed;
}

interface ReportCompanionData {
  sectionHeadings: Map<string, string>;
  hostNameOverride?: { zhName: string; enName: string; targetName: string };
}

function parseReportCompanionData(
  companionSheets: ParsedSheetTab[] | undefined,
  scriptRows: ExtendedScriptRow[],
  speakerMap: Map<string, ExtractedSpeakerInfo>,
  langCode: string,
): ReportCompanionData {
  const sectionHeadings = new Map<string, string>();
  let hostNameOverride: { zhName: string; enName: string; targetName: string } | undefined;

  const setSpeaker = (key: string, targetName: string) => {
    const k = normMatchKey(key);
    const cleanT = stripLeadingGreekDefiniteArticle(
      targetName.replace(/[@]|(?<!:)\/\//g, "").replace(/[,،.:：!?"”«»]/g, "").trim(),
      langCode,
    );
    if (k && cleanT && !speakerMap.has(k)) {
      speakerMap.set(k, { targetName: cleanT });
    }
  };

  // Scan main script rows for explicit host-name row ("主播名" / "换成本语种主播的名字")
  for (const r of scriptRows.slice(0, 25)) {
    const meta = `${r.filterCategory || ""} ${r.remark || ""} ${r.note || ""} ${r.compoundFlag || ""}`;
    if (/主播名|换成本语种主播的名字/.test(meta)) {
      const zhN = (r.chinese || "").split(/\r?\n/)[0].trim();
      const enN = (r.english || "").split(/\r?\n/)[0].trim();
      const tgN = stripLeadingGreekDefiniteArticle(
        (r.targetLanguage || "").split(/\r?\n/)[0].replace(/@|\/\//g, "").trim(),
        langCode,
      );
      if (enN && tgN && !/^I['’]m\b/i.test(enN) && zhN.length <= 12) {
        hostNameOverride = { zhName: zhN, enName: enN, targetName: tgN };
        break;
      }
    }
  }

  if (companionSheets && companionSheets.length > 0) {
    for (const tab of companionSheets) {
      const tName = tab.name.trim();
      if (/^script(?:-ing)?$/i.test(tName) || /其它语种用|片尾/i.test(tName)) continue;
      const isYoutubeHeadingTab = /youtube|时间点标题/i.test(tName);
      const isCaptionTab = /caption|图解/i.test(tName);
      if (!isYoutubeHeadingTab && !isCaptionTab) continue;

      // Locate Chinese / English / Target Language / Note columns dynamically from header row (rows 0..3)
      let hdrIdx = -1;
      let zhCol = -1;
      let enCol = -1;
      let tgtCol = -1;
      let noteCols: number[] = [];

      for (let r = 0; r < Math.min(4, tab.rows.length); r += 1) {
        const row = tab.rows[r] || [];
        const zIdx = row.findIndex((c) => /chinese|中文/i.test((c || "").trim()));
        const eIdx = row.findIndex((c) => /english|英文/i.test((c || "").trim()));
        const tIdx = row.findIndex((c) => /target\s*language|外文|译文/i.test((c || "").trim()));
        if (zIdx >= 0 && tIdx >= 0) {
          hdrIdx = r;
          zhCol = zIdx;
          enCol = eIdx;
          tgtCol = tIdx;
          noteCols = row
            .map((c, idx) => (/note|备注|说明/i.test((c || "").trim()) ? idx : -1))
            .filter((idx) => idx >= 0);
          break;
        }
      }

      // Note: Some Caption sheets have merged/shifted header labels (e.g. Burmese 37 Caption row 2 where Chinese is col 1, English is col 2, Target is col 3)
      if (hdrIdx >= 0 && isCaptionTab) {
        const probeRow = tab.rows[hdrIdx + 1] || [];
        if (
          zhCol >= 2 &&
          /[\u4e00-\u9fa5]/.test(probeRow[1] || "") &&
          /[A-Za-z]/.test(probeRow[2] || "") &&
          probeRow[3]?.trim()
        ) {
          zhCol = 1;
          enCol = 2;
          tgtCol = 3;
          noteCols = [4, 5, 6];
        }
      }
      if (hdrIdx < 0) continue;

      for (let r = hdrIdx + 1; r < tab.rows.length; r += 1) {
        const row = tab.rows[r] || [];
        const rawZh = (row[zhCol] || "").trim();
        const rawEn = enCol >= 0 ? (row[enCol] || "").trim() : "";
        const rawTgt = (row[tgtCol] || "").replace(/@/g, "").replace(/(?<!:)\s*\/\/\s*/g, " ").trim();
        const meta = noteCols.map((ci) => row[ci] || "").join(" ");
        if (!rawTgt || (!rawZh && !rawEn)) continue;

        if (isYoutubeHeadingTab) {
          const singleLineTgt = rawTgt.replace(/\s*\r?\n\s*/g, " ").trim();
          if (rawZh) sectionHeadings.set(normMatchKey(rawZh), singleLineTgt);
          if (rawEn) sectionHeadings.set(normMatchKey(rawEn), singleLineTgt);
          // Also register church / interview subject subheading without "幕后采访" / "Behind-the-Scenes Interview: ... by "
          const churchEnM = /\bby\s+(The Church of Almighty God in [^\n]+)$/i.exec(rawEn);
          const churchZhM = /^(.+?全能神教会)(?:合唱|神话语诗歌|诗歌|舞蹈).*幕后采访$/.exec(rawZh);
          if (churchZhM && churchEnM) {
            // Only use as fallback if exact church heading isn't in main Script
            const kZh = normMatchKey(churchZhM[1]);
            if (kZh && !sectionHeadings.has(kZh)) {
              // Keep exact full heading only for full-title matches
            }
          }
          continue;
        }

        if (isCaptionTab) {
          const zhLine1 = rawZh.split(/\r?\n/)[0].trim();
          const enLine1 = rawEn.split(/\r?\n/)[0].trim();
          const tgtLine1 = rawTgt.split(/\r?\n/)[0].trim();

          if (/主播|换成本语种主播的名字/.test(meta) && enLine1 && tgtLine1 && zhLine1.length <= 12) {
            if (!hostNameOverride) {
              hostNameOverride = { zhName: zhLine1, enName: enLine1, targetName: tgtLine1 };
            }
            continue;
          }

          // Check "<Name>'s Parents" / "XXX的父母" pattern (e.g. "林欣琪的父母 | Lin Xinqi's Parents | လင်ရှင်းချီရဲ့ မိဘများ")
          const parentsZhM = /^([\u4e00-\u9fa5]{2,6})的父母$/.exec(zhLine1);
          const parentsEnM = /^([\p{Lu}][\p{L}\s'’-]{1,24}?)[’']s\s+Parents$/iu.exec(enLine1);
          if (parentsZhM || parentsEnM) {
            const surnameZh = parentsZhM ? parentsZhM[1][0] : "";
            const surnameEn = parentsEnM ? parentsEnM[1].trim().split(/\s+/)[0] : "";
            if (langCode === "my") {
              const myPossM = /^(.+?ရဲ့)\s*မိဘ/.exec(tgtLine1);
              const possPrefix = myPossM ? myPossM[1] : "";
              if (possPrefix) {
                if (surnameZh) {
                  setSpeaker(`${surnameZh}母`, `${possPrefix} မိခင်`);
                  setSpeaker(`${surnameZh}父`, `${possPrefix} ဖခင်`);
                }
                if (surnameEn) {
                  setSpeaker(`${surnameEn}'s Mother`, `${possPrefix} မိခင်`);
                  setSpeaker(`${surnameEn}’s Mother`, `${possPrefix} မိခင်`);
                  setSpeaker(`${surnameEn}'s Father`, `${possPrefix} ဖခင်`);
                  setSpeaker(`${surnameEn}’s Father`, `${possPrefix} ဖခင်`);
                }
              }
            }
            continue;
          }

          // Person name card (including "王芳（化名） | Wang Fang (pseudonym) | ဝမ်ဖန်း (နာမည်လွှဲ)")
          const bareZh = stripParentheticalPseudonym(zhLine1);
          const bareEn = stripParentheticalPseudonym(enLine1);
          const bareTgt = stripParentheticalPseudonym(tgtLine1);
          if (
            bareEn &&
            bareTgt &&
            !/^(?:EP\.?\s*\d+|JUN|JUL|JAN|OCT|20\d\d|At\s+least|Persecution|To\s+protect)/i.test(bareEn) &&
            /^([\p{Lu}][\p{L}'’-]{1,20})(?:\s+[\p{Lu}][\p{L}'’-]{1,22}){0,3}$/u.test(bareEn) &&
            bareZh.length <= 14
          ) {
            setSpeaker(bareEn, bareTgt);
            if (bareZh) setSpeaker(bareZh, bareTgt);
            const enFirst = bareEn.split(/\s+/)[0];
            const cleanTgtNoArt = stripLeadingGreekDefiniteArticle(bareTgt, langCode);
            const tgtFirst = cleanTgtNoArt.split(/\s+/)[0];
            if (enFirst && bareEn.split(/\s+/).length >= 2 && tgtFirst && langCode !== "my" && langCode !== "th") {
              setSpeaker(enFirst, tgtFirst);
            }
          }
        }
      }
    }
  }

  // Dutch family speaker relation localization ("Lin’s Mother" -> "Moeder van Lin", "Lin’s Father" -> "Vader van Lin")
  if (langCode === "nl") {
    for (const r of scriptRows) {
      const ch = (r.character || "").replace(/\s*\([MFmf]\)\s*$/, "").trim();
      const famM = /^([\p{Lu}][\p{L}'’-]{1,18})[’']s\s+(Mother|Father|Sister|Brother|Wife|Husband)$/iu.exec(ch);
      if (famM) {
        const person = famM[1];
        const rel = famM[2].toLowerCase();
        const nlRel =
          rel === "mother"
            ? "Moeder"
            : rel === "father"
              ? "Vader"
              : rel === "sister"
                ? "Zus"
                : rel === "brother"
                  ? "Broer"
                  : rel === "wife"
                    ? "Vrouw"
                    : "Man";
        setSpeaker(`${person}'s ${famM[2]}`, `${nlRel} van ${person}`);
        setSpeaker(`${person}’s ${famM[2]}`, `${nlRel} van ${person}`);
      }
    }
  }

  return { sectionHeadings, ...(hostNameOverride ? { hostNameOverride } : {}) };
}

function buildScriptSpeakerNameMap(
  scriptRows: ExtendedScriptRow[],
  langCode: string,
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
    /^(?:host|caption|title|highlights|introduction|prayer|closing(?:\s+remarks)?|note|narration|part\s*\d*|europe|asia|africa|oceania|north\s+america|south\s+america|latin\s+america|dance|song|hymn|video|chorus|archive\s+footage|video\s+footage)$/i;

  // Pass 1: Name-card Caption / bio-intro rows where English first line is 1-4 capitalized person name words (e.g. "Cocup", "Wilma Rubino", "Indrani Alla", "Wang Fang (pseudonym)")
  for (const r of scriptRows) {
    const ch = (r.character || "").trim();
    if (!/caption/i.test(ch)) continue;
    const enFirstLine = stripParentheticalPseudonym((r.english || "").split(/\r?\n/)[0].trim());
    const tgtFirstLine = stripParentheticalPseudonym((r.targetLanguage || "").split(/\r?\n/)[0].trim());
    const zhFirstLine = stripParentheticalPseudonym((r.chinese || "").split(/\r?\n/)[0].trim());
    if (!enFirstLine || !tgtFirstLine || GENERIC_NON_PERSON_CAPTION_RE.test(enFirstLine)) continue;

    const fullPersonM = /^([\p{Lu}][\p{L}'’-]{1,20})(?:\s+([\p{Lu}][\p{L}'’-]{1,22})){0,3}$/u.exec(enFirstLine);
    if (fullPersonM) {
      const enTokens = enFirstLine.split(/\s+/).filter(Boolean);
      // Guard 1-word captions: must also have a short Chinese name line (<= 10 chars, no sentence punctuation)
      if (enTokens.length === 1 && (!zhFirstLine || zhFirstLine.length > 10 || /[，。！？：；,.!?:;]/.test(zhFirstLine))) {
        continue;
      }
      const enFirst = fullPersonM[1];
      const cleanFullTgt = stripLeadingGreekDefiniteArticle(
        tgtFirstLine.replace(/[,،.:：!?"”«»()@]/g, "").trim(),
        langCode,
      );
      const tgtTokens = cleanFullTgt.split(/\s+/).filter(Boolean);
      if (tgtTokens.length >= 1 && tgtTokens.length <= 5) {
        const useFullNameForSingle =
          enTokens.length === 1 || langCode === "th" || langCode === "my";
        const cleanFirstToken = useFullNameForSingle ? cleanFullTgt : tgtTokens[0];
        if (cleanFullTgt) {
          setIfAbsent(enFirstLine, { targetName: cleanFullTgt });
        }
        if (cleanFirstToken) {
          setIfAbsent(enFirst, { targetName: cleanFirstToken });
        }
        if (zhFirstLine && zhFirstLine.length <= 14) {
          if (/[・·]/.test(zhFirstLine) || enTokens.length === 1 || useFullNameForSingle) {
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
    const bareLabel = label.replace(/[-:：.]\s*$/, "");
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
    if (roleInfo.enTag && preset.narrationTag) {
      if (/^(?:Narration|Short\s+Video):/i.test(out)) {
        const body = out.replace(/^(?:Narration|Short\s+Video):\s*/i, "").trim();
        return {
          text: `${preset.narrationTag} ${body}`.trim(),
          prefixRunText: `${preset.narrationTag} `,
          replacedNote: `${roleInfo.enTag.trim()} → ${preset.narrationTag}`,
        };
      }
      if (/^Short\s+Video:/i.test(roleInfo.enTag)) {
        const bareNarr = preset.narrationTag.replace(/[-:：]\s*$/, "");
        if (!out.startsWith(bareNarr)) {
          return {
            text: `${preset.narrationTag} ${out}`.trim(),
            prefixRunText: `${preset.narrationTag} `,
            replacedNote: `已补充短片前缀 ${preset.narrationTag}`,
          };
        }
      }
    }
    return { text: out };
  }

  if (roleInfo.role === "speaker") {
    const rosterHit = catalog
      ? findRosterMatch(catalog.rosterEntries, roleInfo.zhSpeakerName, roleInfo.enSpeakerName, true)
      : null;
    const latinFallback: ExtractedSpeakerInfo | undefined =
      LATIN_SCRIPT_LANG_RE.test(langCode) &&
      /^[\p{Lu}][\p{L}\s.'’-]{1,42}$/u.test(roleInfo.enSpeakerName)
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
      const cleanSpkName = stripLeadingGreekDefiniteArticle(
        mapHit.targetName.replace(/[-:：]\s*$/, "").trim(),
        langCode,
      );
      const spkLabel =
        langCode === "my"
          ? `${cleanSpkName}-`
          : langCode === "fr"
            ? `${cleanSpkName} :`
            : `${cleanSpkName}:`;
      const escSpk = cleanSpkName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      if (!new RegExp(`^${escSpk}\\s*[-:：]`, "iu").test(out)) {
        return {
          text: `${spkLabel} ${out}`.trim(),
          prefixRunText: `${spkLabel} `,
          replacedNote: `已补充人物前缀 ${spkLabel}`,
          ...(mapHit.fromNarrativeInference ? { inferredSpeakerName: cleanSpkName } : {}),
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

  // 2. Convert multilingual subtitle-"from" citations (Greek "Από το «Ο Λόγος»...", Spanish "de La Palabra...", Thai "จาก พระวจนะฯ...", English "from The Word...", French "tiré de La Parole...", Italian "tratto da La Parola...", German "aus Das Wort...", Dutch "uit Het Woord...", etc.)
  const SUBTITLE_FROM_CITE_RE =
    /(\.?)([”"»“』」])([.。]?)\s*(?:[—–-]\s*)?(?:Από\s+το\s+(?=«?(?:Ο\s+Λόγος|Ακολουθήστε))|de\s+(?=La\s+Palabra|Sigue\s+al\s+Cordero)|from\s+(?=The\s+Word|Follow\s+the\s+Lamb)|tiré\s+de\s+(?=La\s+Parole|Suivre\s+l[’']Agneau)|tratto\s+da\s+(?=La\s+Parola|Seguire\s+l[’']Agnello)|aus\s+(?=„?Das\s+Wort)|uit\s+(?=Het\s+Woord)|จาก\s*(?=พระวจนะ|ติดตามพระเมษโปดก)|trích\s+từ\s+(?=Lời)|mula\s+sa\s+(?=Ang\s+Salita)|dari\s+(?=Firman)|(?:из|із)\s+(?:книги\s+)?(?=«?Слово)|z(?:e)?\s+(?:książki\s+)?(?=„?Słow[oa])|iz\s+(?:knjige\s+)?(?=„?Riječ)|din\s+(?=„?Cuvântul))([^\n]+?)\s*$/gu;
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
    return { text: cleaned, runs: runs.length > 0 ? runs : undefined };
  }

  // Style quoted God's words + optional `(citation)` in blue bold + citeSz blue non-bold inside mixed/pure report scripture rows
  // Supports:
  // 1) Any quote followed by `(citation)` or `[citation]`
  // 2) Quotes preceded by God-says introducer (`λέει:`, `says:`, `dice:`, `dit :`, `phán:`, `กล่าวว่า`, etc.) or paragraph-opening God's words quotes (including multi-paragraph unclosed quotes like Greek #22 R101)
  const GOD_SPEAKER_INTRO_RE =
    /(?:Θεός\s+λέει|God\s+says|Jesús\s+dijo|Jesus\s+said|Dios\s+dice|Dieu\s+dit|Gott\s+sagt|God\s+zegt|phán|กล่าวว่า|ตรัสว่า|ဘုရားသခင်\s*မိန့်တော်မူ)[：:\s]*$/iu;

  const mixedQuoteRe =
    /("([^"]{10,})"|«([^»]{10,})»|“([^”]{10,})”|„([^”"“]{10,})[”“]|«([^»\n]{20,})$|“([^”\n]{20,})$)(\s*(?:\([^()\n]{5,180}\)|\[[^[\]\n]{5,180}\]))?/gu;
  let pos = 0;
  for (const m of rest.matchAll(mixedQuoteRe)) {
    const start = m.index ?? 0;
    const fullQuote = m[1];
    const citeRaw = m[8] ?? "";
    const citePart = citeRaw.trim();
    const beforeSlice = rest.slice(0, start);
    const isUnclosedMultiPara = !citePart && (m[6] !== undefined || m[7] !== undefined);
    const hasGodIntroBefore = GOD_SPEAKER_INTRO_RE.test(beforeSlice) || start === 0;

    if (!citePart && !hasGodIntroBefore) {
      continue;
    }

    if (start > pos) {
      const preText = rest.slice(pos, start);
      // Style `Ο Παντοδύναμος Θεός λέει:` / `Almighty God says:` phrase itself in blue non-bold if source row is pure/mixed God's words
      const godPhraseM =
        /((?:Ο\s+Παντοδύναμος\s+Θεός\s+λέει|Almighty\s+God\s+says|Dios\s+Todopoderoso\s+dice|พระเจ้าผู้ทรงมหิทธิฤทธิ์ตรัสว่า)[：:]\s*)$/iu.exec(
          preText,
        );
      if (godPhraseM && godPhraseM.index !== undefined) {
        if (godPhraseM.index > 0) {
          runs.push({ text: preText.slice(0, godPhraseM.index), bold: false, szHalfPt: bodySz, font });
        }
        runs.push({ text: godPhraseM[1], color: "0000FF", bold: false, szHalfPt: bodySz, font });
      } else {
        runs.push({ text: preText, bold: false, szHalfPt: bodySz, font });
      }
    }

    const qOpen = fullQuote[0];
    if (isUnclosedMultiPara) {
      const qInner = fullQuote.slice(1);
      runs.push({ text: qOpen, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      runs.push({ text: qInner, color: "0000FF", bold: true, szHalfPt: bodySz, font });
    } else {
      const qClose = fullQuote[fullQuote.length - 1];
      const qInner = fullQuote.slice(1, -1);
      runs.push({ text: qOpen, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      runs.push({ text: qInner, color: "0000FF", bold: true, szHalfPt: bodySz, font });
      runs.push({
        text: citePart ? `${qClose} ` : qClose,
        color: "0000FF",
        bold: false,
        szHalfPt: bodySz,
        font,
      });
      if (citePart) {
        runs.push({ text: citePart, color: "0000FF", bold: false, szHalfPt: citeSz, font });
      }
    }

    let endIdx = start + m[0].length;
    if (pChar && rest.slice(endIdx, endIdx + pChar.length) === pChar) {
      runs.push({ text: pChar, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      endIdx += pChar.length;
    }
    pos = endIdx;
  }
  if (pos < rest.length) {
    runs.push({ text: rest.slice(pos), bold: false, szHalfPt: bodySz, font });
  }

  return { text: cleaned, runs: runs.length > 0 ? runs : undefined };
}

/**
 * Syncs updated English dialogue from the script's `English（标you）` column back to Word Col 2
 * when the script's dialogue text was edited after the base `.docx` was exported:
 * - Strips `(you)` / `(s)` / `(pl)` markers and normalizes curly quotes.
 * - Strictly preserves any leading timestamps/dates AND paragraph-leading speaker names (`Host:`, `Lin’s Mother:`, etc.).
 */
function syncReportCol2EnglishDialogue(
  baseEn: string,
  spanRows: ExtendedScriptRow[],
  baseCol1FirstRunBlue: boolean,
): { englishAfter?: string; englishRuns?: DocxRun[] } {
  const rawBase = (baseEn || "").trim();
  if (!rawBase || spanRows.length === 0) return {};
  // Never rewrite pure [NOTE] blocks or multi-paragraph scripture blocks with complex embedded citations
  if (/^\[NOTE\]/i.test(rawBase)) return {};

  // Split leading timestamp(s) + speaker prefix (e.g. "[00:01:12] Host: " or "2025-06-25 Lin’s Mother: " or "Host: ")
  const leadTimestampM =
    /^((?:\[\d{1,2}:\d{2}(?::\d{2}){0,2}\]\s*|\d{1,2}:\d{2}:\d{2}(?::\d{2})?\s+)+)/.exec(rawBase);
  const tsPrefix = leadTimestampM ? leadTimestampM[1] : "";
  const afterTs = rawBase.slice(tsPrefix.length);

  const leadSpeakerM = /^([\p{Lu}][\p{L}\s.'’-]{0,42}:\s+)/u.exec(afterTs);
  const spkPrefix = leadSpeakerM ? leadSpeakerM[1] : "";
  const preservedPrefix = `${tsPrefix}${spkPrefix}`;
  const baseDialogue = afterTs.slice(spkPrefix.length).trim();
  if (!baseDialogue) return {};

  // If baseDialogue contains an article-format `(The Word, Vol. ...)` or `(Follow the Lamb...)` citation, keep base Col 2 intact so inline citation formatting isn't lost
  if (/\((?:The\s+Word,\s*Vol\.|Follow\s+the\s+Lamb)/i.test(baseDialogue)) {
    return {};
  }

  // Reconstruct English dialogue from matched script rows (excluding pure Subtitle citation band rows)
  const enParts: string[] = [];
  for (const r of spanRows) {
    if (/^subtitle$/i.test((r.character || "").trim())) continue;
    let part = stripEnglishPluralMarkers((r.english || "").replace(/@|(?<!:)\/\//g, " "))
      .replace(/\s*\r?\n\s*/g, " ")
      .replace(/\s{2,}/g, " ")
      .trim();
    if (!part) continue;
    if (
      r.chinese &&
      r.chinese.trim().length <= 10 &&
      baseDialogue.includes(`(${part})`) &&
      !part.startsWith("(")
    ) {
      part = `(${part})`;
    }
    enParts.push(part);
  }
  if (enParts.length === 0) return {};

  const scriptDialogue = applyLanguageSpecialCleanup(enParts.join(" "), "en").replace(/\s{2,}/g, " ").trim();
  if (!scriptDialogue) return {};

  // Safety length guard: only sync when matched script rows cover the dialogue paragraph (prevents partial matches from truncating Col 2 while allowing editorial expansions)
  if (
    (baseDialogue.length > 24 && scriptDialogue.length < baseDialogue.length * 0.55) ||
    scriptDialogue.length > Math.max(baseDialogue.length * 2.6, baseDialogue.length + 160)
  ) {
    return {};
  }

  if (scriptDialogue === baseDialogue) {
    return {};
  }

  const nextEn = `${preservedPrefix}${scriptDialogue}`;
  if (!preservedPrefix) {
    return { englishAfter: nextEn };
  }
  const runs: DocxRun[] = [];
  if (tsPrefix) {
    runs.push({ text: tsPrefix, bold: false, szHalfPt: 24, font: "Times New Roman" });
  }
  if (spkPrefix) {
    runs.push({
      text: spkPrefix,
      ...(baseCol1FirstRunBlue ? { color: "0000FF" } : {}),
      bold: true,
      szHalfPt: 24,
      font: "Times New Roman",
    });
  }
  runs.push({ text: scriptDialogue, bold: false, szHalfPt: 24, font: "Times New Roman" });
  return { englishAfter: nextEn, englishRuns: runs };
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
    companionSheets,
    speakerPresets = [],
    catalog,
    specialProfiles = [],
  } = input;

  const scriptRows = scriptDoc.rows.filter((r) => !isIgnorableScriptRow(r));
  const preset = resolveSpeakerPreset(langName, speakerPresets);
  const typo = getLanguageTypographySpec(langName || rule.langCode);
  const speakerMap = buildScriptSpeakerNameMap(scriptRows, rule.langCode, catalog);
  const companionData = parseReportCompanionData(companionSheets, scriptDoc.rows, speakerMap, rule.langCode);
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

    // 3. Fixed editorial section headings (重点提要 / 主播导语 / 祷告 / 主祷文 / 主播结语) & Youtube时间点标题 companion headings -> resolve without advancing cursor!
    const companionHeadingHit =
      zh.trim().length <= 48 && !/^【(?:主持人|主播|记者|说明|短片)】/.test(zh.trim())
        ? companionData.sectionHeadings.get(normMatchKey(zh)) ??
          (en.trim() ? companionData.sectionHeadings.get(normMatchKey(en)) : undefined)
        : undefined;
    const fixedHeading = resolveFixedSectionHeading(zh, en, preset);
    if (fixedHeading || companionHeadingHit) {
      const resolvedHeadingText =
        companionHeadingHit || (fixedHeading && !fixedHeading.missingPreset ? fixedHeading.heading : "");
      if (!resolvedHeadingText) {
        previewRows.push({
          rowIndex: i,
          semantic: "speaker_heading",
          status: "warning",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: "",
          note: fixedHeading?.label ?? "未配置固定小标题译文，已留空",
          comment: `报道筛选总表未配置固定小标题「${zh.trim() || en.trim()}」的对应语种译文，已留空请人工补充`,
        });
        continue;
      }
      const cleanHead = applyLanguageSpecialCleanup(resolvedHeadingText, rule.langCode, { isTitle: true });
      previewRows.push({
        rowIndex: i,
        semantic: "speaker_heading",
        status: "matched",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: cleanHead,
        targetRuns: [
          {
            text: cleanHead,
            ...(row.cells[0]?.hasBlue || row.cells[1]?.hasBlue ? { color: "0000FF" } : {}),
            bold: true,
            szHalfPt: rowBodySz,
            font: typo.fontFamily,
          },
        ],
        note: companionHeadingHit ? "已从时间点标题工作表匹配小标题" : (fixedHeading?.label ?? "已替换标准小标题"),
      });
      continue;
    }

    // 3b. Guard numbered outline headings (e.g. "一、个人基本信息" / "IV. Changes and Gains...") that editors added to the article but do NOT exist in the video script -> NEVER let them jump `cursor` into future dialogue!
    const isNumberedOutlineHeading =
      /^(?:[一二三四五六七八九十]+[、.．]\s*|[（(][一二三四五六七八九十]+[)）]\s*)\S/.test(zh.trim()) ||
      /^[IVXLCDM]+\.\s+[A-Z]/.test(en.trim());
    if (isNumberedOutlineHeading) {
      const peek = alignParagraphToScriptRows(zh, en, scriptRows, cursor);
      const isGenuineScriptHeading =
        peek.span.rows.length > 0 &&
        peek.span.confidence >= 0.68 &&
        peek.nextCursor - cursor <= 5 &&
        peek.span.rows.every((r) => /^(?:caption|title|subtitle)/i.test((r.character || "").trim()));
      if (!isGenuineScriptHeading) {
        previewRows.push({
          rowIndex: i,
          semantic: "speaker_heading",
          status: existingTarget.trim() ? "matched" : "warning",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: existingTarget,
          note: "文章新增章节小标题（剧本无此行，保持游标不跳行）",
          ...(existingTarget.trim()
            ? {}
            : { comment: `文章新增章节小标题「${zh.trim()}」不在视频剧本中，请人工补译` }),
        });
        continue;
      }
    }

    const { span, nextCursor } = alignParagraphToScriptRows(zh, en, scriptRows, cursor);
    if (span.rows.length > 0) cursor = nextCursor;

    const pCharForRow = getSafePeriodChar(rule);
    const preparedTargetParts = span.rows.map((r) => {
      let t = (r.targetLanguage || "").replace(/@/g, "").replace(/(?<!:)\s*\/\/\s*/g, " ").trim();
      if (!t) return "";
      const rowMeta = `${r.compoundFlag || ""} ${r.remark || ""} ${r.note || ""} ${r.subtitleRemark || ""}`;
      const rZhTrim = (r.chinese || "").trim();
      if (/结尾加句[号点]|句尾加句[号点]/.test(rowMeta) && pCharForRow && !/[.。!?！？။։।។]$/.test(t)) {
        t = `${t}${pCharForRow}`;
      }
      const isParenthesizedInterjectionInArticle =
        rZhTrim.length > 0 &&
        rZhTrim.length <= 12 &&
        (zh.includes(`（${rZhTrim}）`) || zh.includes(`(${rZhTrim})`)) &&
        !/^[（(]/.test(t);
      if ((/加括号/.test(rowMeta) || isParenthesizedInterjectionInArticle) && !/^[（(]/.test(t)) {
        t = `(${t})`;
      }
      return t;
    });

    let assembled = joinTargetParts(
      preparedTargetParts,
      rule,
      span.rows.map((r) => r.english),
      span.rows.map((r) => r.chinese),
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

    // Speaker label replacement (Host female/male, [NOTE], named speaker like 【琳达】 / 【罗密欧】 / 【文英】 / 【林母】 / 【科卡普】)
    const roleInfo = detectReportSpeakerRole(zh, en, span.rows[0]?.character);
    if (
      roleInfo.role === "host" &&
      companionData.hostNameOverride?.enName &&
      companionData.hostNameOverride?.targetName &&
      assembled.includes(companionData.hostNameOverride.enName)
    ) {
      assembled = assembled
        .split(companionData.hostNameOverride.enName)
        .join(companionData.hostNameOverride.targetName);
      notes.push(`已替换本语种主播名 ${companionData.hostNameOverride.targetName}`);
    }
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
    const hasEmbeddedGodWordsInRow =
      semantic === "mixed_god_words" ||
      semantic === "god_words" ||
      /《话[・·]|The\s+Word,\s*Vol\.|全能神说[：:]|Almighty\s+God\s+says:/i.test(`${zh} ${en}`);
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
      hasEmbeddedGodWordsInRow,
      isBlueNonBoldLyric,
      rule.periodMode === "outside" && !rule.periodInsideQuoteNotAfterCitation,
    );
    assembled = styled.text;
    const isBlueBoldSubheading =
      semantic === "speaker_heading" &&
      Boolean(row.cells[1]?.hasBlue || row.cells[0]?.hasBlue) &&
      Boolean(row.cells[1]?.hasBold || row.cells[0]?.hasBold);
    const titleRuns: DocxRun[] | undefined =
      (semantic === "title" || isBlueBoldSubheading) && assembled
        ? [
            {
              text: assembled,
              ...(row.cells[1]?.hasBlue || row.cells[0]?.hasBlue ? { color: "0000FF" } : {}),
              bold: true,
              szHalfPt: semantic === "title" ? typo.titleHalfPt : rowBodySz,
              font: typo.fontFamily,
            },
          ]
        : undefined;

    const col2EnSync =
      semantic !== "title" &&
      semantic !== "citation" &&
      !hasEmbeddedGodWordsInRow
        ? syncReportCol2EnglishDialogue(en, span.rows, prefixIsBlue)
        : {};
    if (col2EnSync.englishAfter) {
      notes.push("已同步剧本最新英文台词（保留人名/时间点）");
    }

    previewRows.push({
      rowIndex: i,
      semantic,
      status,
      chinese: zh,
      english: en,
      ...(col2EnSync.englishAfter ? { englishAfter: col2EnSync.englishAfter } : {}),
      ...(col2EnSync.englishRuns ? { englishRuns: col2EnSync.englishRuns } : {}),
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
