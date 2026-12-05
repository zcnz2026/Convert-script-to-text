import {
  inferHostGenderFromText,
  resolveSpeakerPreset,
} from "../catalog/host-gender-presets";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
} from "../catalog/special-rules";
import { classifyDocxRow } from "../docx/docx-model";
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
import type {
  ReportToArticleInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

function detectReportSpeakerRole(
  zh: string,
  en: string,
): { role: "host" | "note" | "narration" | "speaker" | "none"; zhTag: string; enTag: string } {
  const z = (zh || "").trim();
  const e = (en || "").trim();
  if (/^【(?:主持人|主播)】/.test(z) || /^Host:/i.test(e)) {
    return {
      role: "host",
      zhTag: /^【[^】]+】/.exec(z)?.[0] ?? "",
      enTag: /^Host:\s*/i.exec(e)?.[0] ?? "",
    };
  }
  if (/^【说明】/.test(z) || /^\[NOTE\]/i.test(e)) {
    return {
      role: "note",
      zhTag: "【说明】",
      enTag: "[NOTE]",
    };
  }
  if (/^【短片旁白】/.test(z) || /^Narration:/i.test(e)) {
    return {
      role: "narration",
      zhTag: "【短片旁白】",
      enTag: "Narration:",
    };
  }
  if (/^【[^】]+】/.test(z) && /^[A-Z][a-zA-Z\s]{1,24}:/.test(e)) {
    return {
      role: "speaker",
      zhTag: /^【[^】]+】/.exec(z)?.[0] ?? "",
      enTag: /^[A-Z][a-zA-Z\s]{1,24}:/.exec(e)?.[0] ?? "",
    };
  }
  return { role: "none", zhTag: "", enTag: "" };
}

function applyLocalizedSpeakerLabel(
  targetText: string,
  roleInfo: ReturnType<typeof detectReportSpeakerRole>,
  resolvedGender: "female" | "male",
  hostFemaleLabel: string,
  hostMaleLabel: string,
  noteLabel: string,
  narrationLabel?: string,
): { text: string; replacedNote?: string } {
  let out = (targetText || "").trim();
  if (!out) return { text: out };

  if (roleInfo.role === "host") {
    const label = resolvedGender === "male" ? hostMaleLabel : hostFemaleLabel;
    if (/^Host:/i.test(out)) {
      out = out.replace(/^Host:\s*/i, `${label} `).trim();
      return { text: out, replacedNote: `Host → ${label}` };
    }
    if (!out.startsWith(label.replace(/[:：]\s*$/, ""))) {
      out = `${label} ${out}`.trim();
      return { text: out, replacedNote: `已补充主持人前缀 ${label}` };
    }
    return { text: out };
  }

  if (roleInfo.role === "note") {
    if (/^\[NOTE\]/i.test(out)) {
      out = out.replace(/^\[NOTE\]\s*/i, `${noteLabel} `).trim();
      return { text: out, replacedNote: `[NOTE] → ${noteLabel}` };
    }
    if (!out.startsWith("[") && !out.startsWith(noteLabel)) {
      out = `${noteLabel} ${out}`.trim();
      return { text: out, replacedNote: `已补充说明前缀 ${noteLabel}` };
    }
    return { text: out };
  }

  if (roleInfo.role === "narration" && narrationLabel) {
    if (/^Narration:/i.test(out)) {
      out = out.replace(/^Narration:\s*/i, `${narrationLabel} `).trim();
      return { text: out, replacedNote: `Narration → ${narrationLabel}` };
    }
  }

  return { text: out };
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

    if (semantic === "ellipsis") {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "matched",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: "............",
        note: "省略号分隔行",
      });
      continue;
    }

    const { span, nextCursor } = alignParagraphToScriptRows(zh, en, scriptRows, cursor);
    if (span.rows.length > 0) cursor = nextCursor;

    let assembled = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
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

    // Speaker label replacement (Host female/male, [NOTE], etc.)
    const roleInfo = detectReportSpeakerRole(zh, en);
    if (roleInfo.role !== "none") {
      const applied = applyLocalizedSpeakerLabel(
        assembled,
        roleInfo,
        resolvedGender,
        preset.hostFemale,
        preset.hostMale,
        preset.noteTag,
        preset.narrationTag,
      );
      assembled = applied.text;
      if (applied.replacedNote) notes.push(applied.replacedNote);
    }

    // Apply fixed report statements (主播导语 / 主播结语 / 代讲声明) when configured in preset
    const cleanZhTrim = zh.trim();
    if (/^主播导语$/.test(cleanZhTrim) && preset.introHeading) {
      assembled = preset.introHeading;
      notes.push("已替换为标准主播导语标题");
    } else if (/^(?:主播结语|主持人结语)$/.test(cleanZhTrim) && preset.closingHeading) {
      assembled = preset.closingHeading;
      notes.push("已替换为标准主播结语标题");
    } else if (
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

    // Citation conversion (subtitle band -> article parentheses/dash/vol4)
    if (semantic === "citation") {
      const isAfterLyrics = prevSem === "hymn_lyrics" || prevSem === "ellipsis";
      const converted = formatArticleCitation(assembled, prevSem, catalog, rule, isAfterLyrics);
      if (converted && converted !== assembled) {
        assembled = converted;
        notes.push("已将字幕版摘自转为文章版");
      }
    } else if (semantic === "god_words" || semantic === "mixed_god_words") {
      assembled = applyArticleTypographyRules(assembled, rule, { isGodWords: true });
      notes.push("已保留报道剧本神话并清洗标点");
    } else if (semantic === "hymn_lyrics") {
      assembled = applyArticleTypographyRules(assembled, rule, { isHymnLine: true });
      notes.push("已对齐诗歌歌词");
    } else {
      assembled = applyLanguageSpecialCleanup(assembled, rule.langCode, { isTitle: semantic === "title" });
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

    // Check if script row carried H-column manual notes (e.g. add period/parens)
    const manualHints = span.rows
      .map((r) => r.extraNote || r.note)
      .filter((n) => n && !/不用录制|上一期|往期|重复/.test(n));
    if (manualHints.length > 0 && reportKind !== "persecution") {
      status = "warning";
      const hintStr = [...new Set(manualHints)].slice(0, 2).join("；");
      notes.push(`剧本提示: ${hintStr}`);
      comment = `剧本备注提示：${hintStr}`;
    }

    previewRows.push({
      rowIndex: i,
      semantic,
      status,
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: assembled,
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
