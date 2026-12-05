import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
} from "../catalog/special-rules";
import { classifyDocxRow } from "../docx/docx-model";
import { normMatchKey } from "../engine/text-matcher";
import {
  alignParagraphToScriptRows,
  applyArticleTypographyRules,
  cellHasBlueStyle,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  hasIgnoredGreenStyle,
  isIgnorableScriptRow,
  isRtlLanguage,
  joinTargetParts,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnLineInCatalog,
  similarityScore,
} from "./shared-helpers";
import type {
  TrilingualUpdateInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

function findMatchingBaseRow(
  zh: string,
  en: string,
  baseRows: TrilingualUpdateInput["zhEnBaseDocx"]["rows"],
  startIdx: number,
): { rowIdx: number; score: number } {
  let bestIdx = -1;
  let bestScore = 0;
  const end = Math.min(baseRows.length, startIdx + 12);
  for (let i = Math.max(0, startIdx - 3); i < end; i += 1) {
    const bZh = baseRows[i]?.cells[0]?.text ?? "";
    const bEn = baseRows[i]?.cells[1]?.text ?? "";
    const s = Math.max(similarityScore(zh, bZh), similarityScore(en, bEn));
    if (s > bestScore) {
      bestScore = s;
      bestIdx = i;
    }
  }
  return { rowIdx: bestIdx, score: bestScore };
}

function isScriptureScriptRow(zh: string, en: string): boolean {
  const s = `${zh} ${en}`;
  return (
    /^(?:全能神说|神说|主耶稣说)[：:]/.test(zh.trim()) ||
    /^(?:Almighty God says|God says|The Lord Jesus says):/i.test(en.trim()) ||
    /^——?\s*《话/.test(zh.trim()) ||
    /^(?:from\s+)?The Word,\s*Vol\./i.test(en.trim()) ||
    /《话・卷/.test(s)
  );
}

export function runTrilingualUpdate(input: TrilingualUpdateInput): WorkflowRunResult {
  const { mode, langName, rule, oldTrilingualDocx, zhEnBaseDocx, newScriptDoc, catalog, specialProfiles = [] } = input;

  if (mode === "dialogue_and_scripture" && !newScriptDoc) {
    throw new Error("「完整更新三语台词和神话和摘自」模式必须上传/提供新版剧本表格");
  }

  const dialogueScriptRows = newScriptDoc
    ? newScriptDoc.rows.filter((r) => !isIgnorableScriptRow(r) && !isScriptureScriptRow(r.chinese, r.english))
    : [];

  const previewRows: WorkflowRowPreview[] = [];
  let scriptCursor = 0;
  let baseCursor = 0;

  for (let i = 0; i < oldTrilingualDocx.rows.length; i += 1) {
    const row = oldTrilingualDocx.rows[i];
    const oldZh = row.cells[0]?.text ?? "";
    const oldEn = row.cells[1]?.text ?? "";
    const oldTarget = row.cells[2]?.text ?? "";
    const semantic = classifyDocxRow(row);
    const isBlue = cellHasBlueStyle(oldTrilingualDocx, i, 0) || semantic !== "dialogue";
    const hasGreenMarker = hasIgnoredGreenStyle(oldTrilingualDocx, i);

    if (!oldZh.trim() && !oldEn.trim() && !oldTarget.trim()) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: oldTarget,
        note: "空行保留",
      });
      continue;
    }

    // Cross-reference zhEnBaseDocx to detect truncation or subject modification
    const baseMatch = findMatchingBaseRow(oldZh, oldEn, zhEnBaseDocx.rows, baseCursor);
    if (baseMatch.rowIdx >= 0 && baseMatch.score >= 0.45) {
      baseCursor = baseMatch.rowIdx + 1;
    }
    const baseRow = baseMatch.rowIdx >= 0 ? zhEnBaseDocx.rows[baseMatch.rowIdx] : undefined;
    const baseZh = baseRow?.cells[0]?.text ?? "";
    const baseEn = baseRow?.cells[1]?.text ?? "";

    const baseHasTruncation = /(?:……|\.\.\.|…|\[…\])/.test(`${baseZh} ${baseEn}`);
    const baseDiffersFromOld =
      Boolean(baseRow) &&
      baseMatch.score >= 0.5 &&
      (normMatchKey(baseZh) !== normMatchKey(oldZh) || normMatchKey(baseEn) !== normMatchKey(oldEn));

    const isScriptureLike =
      semantic === "god_words" ||
      semantic === "mixed_god_words" ||
      semantic === "citation" ||
      semantic === "bible" ||
      semantic === "hymn_title" ||
      semantic === "hymn_lyrics" ||
      isBlue;

    // Mode B Step 1: Dialogue update (non-scripture black text)
    if (!isScriptureLike || semantic === "dialogue" || semantic === "title" || semantic === "author") {
      if (mode === "scripture_only") {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "skipped",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: oldTarget,
          note: hasGreenMarker ? "纯台词/非神话行（已忽略旧稿绿字标记）" : "只更新神话模式：台词保持不变",
        });
        continue;
      }

      // Mode B: compare old dialogue against new script
      const { span, nextCursor } = alignParagraphToScriptRows(
        baseZh || oldZh,
        baseEn || oldEn,
        dialogueScriptRows,
        scriptCursor,
      );
      if (span.rows.length > 0) scriptCursor = nextCursor;

      if (span.rows.length === 0) {
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: oldTarget,
          note: "完整更新模式：未在新剧本中对齐到此台词段，暂保留旧稿",
          comment: "新剧本未匹配到此台词段，请人工核对是否删改",
        });
        continue;
      }

      const newZh = span.rows.map((r) => r.chinese).join("").trim();
      const newEn = span.rows.map((r) => r.english).join(" ").replace(/\s{2,}/g, " ").trim();
      const newTarget = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);

      const zhChanged = Boolean(newZh) && normMatchKey(newZh) !== normMatchKey(oldZh);
      const enChanged = Boolean(newEn) && normMatchKey(newEn) !== normMatchKey(oldEn);
      const tgtChanged = Boolean(newTarget) && normMatchKey(newTarget) !== normMatchKey(oldTarget);

      const diffParts: string[] = [];
      if (zhChanged) diffParts.push("中文");
      if (enChanged) diffParts.push("英文");
      if (tgtChanged) diffParts.push("外文");

      previewRows.push({
        rowIndex: i,
        semantic,
        status: "matched",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: newTarget || oldTarget,
        ...(zhChanged ? { chineseAfter: newZh } : {}),
        ...(enChanged ? { englishAfter: newEn } : {}),
        matchedScriptLines: span.rows.map((r) => r.line || String(r.rowIndex)),
        note:
          diffParts.length > 0
            ? `台词有改动并已更新（${diffParts.join("/")}）`
            : "台词与新剧本一致，无需改动",
      });
      continue;
    }

    // Step 2 (Both Mode A & Mode B): Scripture, hymn, bible & citation update
    if (semantic === "citation") {
      const prevSem = i > 0 ? classifyDocxRow(oldTrilingualDocx.rows[i - 1]) : "dialogue";
      const isDash = prevSem === "hymn_lyrics" || prevSem === "ellipsis";
      const updatedCite = formatArticleCitation(baseZh || oldZh, semantic, catalog, rule, isDash);
      const changed = updatedCite && updatedCite !== oldTarget;
      previewRows.push({
        rowIndex: i,
        semantic,
        status: catalog ? "matched" : "warning",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: catalog && updatedCite ? updatedCite : oldTarget,
        ...(baseZh && normMatchKey(baseZh) !== normMatchKey(oldZh) ? { chineseAfter: baseZh } : {}),
        ...(baseEn && normMatchKey(baseEn) !== normMatchKey(oldEn) ? { englishAfter: baseEn } : {}),
        note: catalog
          ? changed
            ? "已按最新摘自表更新"
            : "摘自已是最新版本"
          : "离线模式：待加载摘自汇总表核对更新",
      });
      continue;
    }

    if (baseHasTruncation || baseDiffersFromOld) {
      // Preserve old/base carefully and flag with a comment instead of blindly overwriting!
      const formattedTarget = applyArticleTypographyRules(oldTarget, rule, {
        isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
        isHymnLine: semantic === "hymn_lyrics",
      });
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "warning",
        chinese: oldZh,
        english: enForDisplay(oldEn, baseEn),
        targetBefore: oldTarget,
        targetAfter: formattedTarget || oldTarget,
        note: baseHasTruncation
          ? "对照中英底稿发现截取/省略号，为防误改已保留并加批注"
          : "对照中英底稿发现主语/文本差异（可能改主语），已加批注提醒",
        comment: baseHasTruncation
          ? "中英底稿显示此处存在截取，请人工核对三语截取位置后再替换"
          : "旧稿与中英底稿存在差异（疑为修改主语），更新神话时请勿直接覆盖人称修改",
      });
      continue;
    }

    if (catalog) {
      if (semantic === "bible") {
        const b = lookupBibleInCatalog(oldZh, oldEn, catalog, specialProfiles);
        previewRows.push({
          rowIndex: i,
          semantic,
          status: b.found && !b.fromOnlineBible ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: b.found ? b.targetText : oldTarget,
          note: b.found ? b.note : "圣经库未命中，暂保留旧稿经文",
          ...(b.comment ? { comment: b.comment } : {}),
        });
        continue;
      }

      if (semantic === "hymn_lyrics") {
        const h = lookupHymnLineInCatalog(oldZh, oldEn, catalog, rule);
        previewRows.push({
          rowIndex: i,
          semantic,
          status: h.found ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: h.found ? h.targetText : oldTarget,
          note: h.found ? h.note : "诗歌库未命中，暂保留旧稿",
        });
        continue;
      }

      const g = lookupGodWordsInCatalog(oldZh, oldEn, catalog, rule, specialProfiles);
      previewRows.push({
        rowIndex: i,
        semantic,
        status: g.found && !g.isTruncatedOrModified ? "matched" : "warning",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: g.found && !g.isTruncatedOrModified ? g.targetText : oldTarget,
        note: g.found ? g.note : "单篇库未命中，暂保留旧稿",
        ...(g.comment ? { comment: g.comment } : {}),
      });
      continue;
    }

    // Offline fallback: normalize typography (e.g., 双改单) and flag for cloud catalog verification
    const refreshed = applyArticleTypographyRules(oldTarget, rule, {
      isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
      isHymnLine: semantic === "hymn_lyrics",
    });
    const extraComments = collectLanguageSpecialComments(`${refreshed} ${oldZh} ${oldEn}`, rule.langCode, {
      isBible: semantic === "bible",
      isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
      isTruncated: baseHasTruncation,
      customProfiles: specialProfiles,
    });
    const commentText = [
      "待加载云端单篇库后核对此处三语神话是否为最新版本",
      ...extraComments,
    ].join("；");

    previewRows.push({
      rowIndex: i,
      semantic,
      status: "warning",
      chinese: oldZh,
      english: oldEn,
      targetBefore: oldTarget,
      targetAfter: applyLanguageSpecialCleanup(refreshed || oldTarget, rule.langCode, {
        isBible: semantic === "bible",
        isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
      }),
      note: "已识别蓝色神话/诗歌/摘自槽位并刷新标点（加载单篇库后将自动替换最新译文）",
      comment: commentText,
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "trilingual-update",
      title: oldTrilingualDocx.topParagraphs[0] || "三语更新结果",
      langName,
      modeLabel:
        mode === "scripture_only"
          ? "三语更新 · 仅更新三语神话和摘自"
          : "三语更新 · 完整更新三语台词和神话和摘自",
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: oldTrilingualDocx,
      sourceScript: newScriptDoc,
      isRtl: isRtlLanguage(rule),
    },
    rule,
  );
}

function enForDisplay(oldEn: string, baseEn: string): string {
  return oldEn || baseEn;
}
