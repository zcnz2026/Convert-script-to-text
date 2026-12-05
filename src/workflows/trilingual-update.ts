import type { LanguageCatalog } from "../catalog/catalog-types";
import type { LanguageSpecialRuleProfile } from "../catalog/special-rules";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
} from "../catalog/special-rules";
import {
  classifyDocxRow,
  type DocxRun,
  type DocxTableRow,
  extractCellStyledSegments,
  extractStyledSegmentsFromRow,
  getRowCommentTexts,
} from "../docx/docx-model";
import type { ExtendedScriptRow } from "../docx/script-table-reader";
import { normalizeBlockInnerQuotes, stripOuterDoubleQuotes } from "../engine/punctuation";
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
  lookupHymnTitleInCatalog,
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
  const typo = getLanguageTypographySpec(langName || rule.langCode);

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

    // Cross-reference zhEnBaseDocx to detect truncation or subject modification (and editorial Word comments)
    const baseMatch = findMatchingBaseRow(oldZh, oldEn, zhEnBaseDocx.rows, baseCursor);
    if (baseMatch.rowIdx >= 0 && baseMatch.score >= 0.45) {
      baseCursor = baseMatch.rowIdx + 1;
    }
    const baseRow = baseMatch.rowIdx >= 0 ? zhEnBaseDocx.rows[baseMatch.rowIdx] : undefined;
    const baseZh = baseRow?.cells[0]?.text ?? "";
    const baseEn = baseRow?.cells[1]?.text ?? "";
    const baseRowComments =
      baseMatch.rowIdx >= 0 ? getRowCommentTexts(zhEnBaseDocx, baseMatch.rowIdx) : [];

    const effectiveZh = baseZh || oldZh;
    const effectiveEn = baseEn || oldEn;
    const zhSyncNeeded = Boolean(baseZh) && normMatchKey(baseZh) !== normMatchKey(oldZh);
    const enSyncNeeded = Boolean(baseEn) && normMatchKey(baseEn) !== normMatchKey(oldEn);

    const baseHasTruncation = /(?:……|\.\.\.|…|\[…\])/.test(`${effectiveZh} ${effectiveEn}`);
    const baseDiffersFromOld =
      Boolean(baseRow) &&
      baseMatch.score >= 0.5 &&
      (zhSyncNeeded || enSyncNeeded);
    const baseEditorialHint =
      baseRowComments.length > 0
        ? `中英底稿批注：${baseRowComments.join("；")}`
        : baseDiffersFromOld
          ? "中英底稿与旧稿存在截取或人称微调差异，请结合中英底稿复核"
          : "";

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

      // Mode B: for title/author where ZH & EN in zhEnBaseDocx did NOT change from oldTrilingualDocx, preserve oldTarget directly
      if (
        (semantic === "title" || semantic === "author") &&
        oldTarget.trim() &&
        (!baseRow || (normMatchKey(baseZh) === normMatchKey(oldZh) && normMatchKey(baseEn) === normMatchKey(oldEn)))
      ) {
        // Still advance scriptCursor past script title/author row so dialogue alignment starts cleanly
        const { span, nextCursor } = alignParagraphToScriptRows(
          (baseZh || oldZh).replace(/^\d{1,4}[\s　.]+/, "").trim(),
          (baseEn || oldEn).replace(/^\d{1,4}[.\s]+/, "").trim(),
          dialogueScriptRows,
          scriptCursor,
        );
        if (span.rows.length > 0) scriptCursor = nextCursor;
        previewRows.push({
          rowIndex: i,
          semantic,
          status: "matched",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: oldTarget,
          note: semantic === "title" ? "标题中英文未改动，保留原三语定稿标题" : "作者行未改动，保留原三语定稿",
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
      const rawNewTarget = joinTargetParts(span.rows.map((r) => r.targetLanguage), rule);
      const newTarget = applyLanguageSpecialCleanup(rawNewTarget, rule.langCode, {
        isTitle: semantic === "title",
      });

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

    // Step 2 (Both Mode A & Mode B): Update ALL blue parts (神话, 摘自, 诗歌, 经文) cropped by 中英底稿, content from 单篇/云端库
    if (semantic === "citation") {
      const prevSem = i > 0 ? classifyDocxRow(oldTrilingualDocx.rows[i - 1]) : "dialogue";
      const isDash = prevSem === "hymn_lyrics" || prevSem === "ellipsis";
      const updatedCite = formatArticleCitation(effectiveZh, semantic, catalog, rule, isDash);
      const changed = updatedCite && updatedCite !== oldTarget;
      previewRows.push({
        rowIndex: i,
        semantic,
        status: catalog ? "matched" : "warning",
        chinese: oldZh,
        english: oldEn,
        targetBefore: oldTarget,
        targetAfter: catalog && updatedCite ? updatedCite : oldTarget,
        ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
        ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
        note: catalog
          ? changed
            ? "已按最新摘自表更新"
            : "摘自已是最新版本"
          : "离线模式：待加载摘自汇总表核对更新",
      });
      continue;
    }

    if (catalog) {
      if (semantic === "hymn_title") {
        const ht = lookupHymnTitleInCatalog(effectiveZh, effectiveEn, catalog, rule);
        previewRows.push({
          rowIndex: i,
          semantic,
          status: ht.found ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: ht.found ? ht.targetText : oldTarget,
          ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
          ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
          note: ht.found ? ht.note : "诗歌表未命中该歌名，暂保留旧稿",
        });
        continue;
      }

      if (semantic === "hymn_lyrics") {
        const h = lookupHymnLineInCatalog(effectiveZh, effectiveEn, catalog, rule);
        previewRows.push({
          rowIndex: i,
          semantic,
          status: h.found ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: h.found ? h.targetText : oldTarget,
          ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
          ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
          note: h.found ? h.note : "诗歌库未命中，暂保留旧稿",
        });
        continue;
      }

      if (semantic === "bible") {
        const b = lookupBibleInCatalog(effectiveZh, effectiveEn, catalog, specialProfiles);
        const comments = [b.comment, baseEditorialHint].filter(Boolean).join("；");
        previewRows.push({
          rowIndex: i,
          semantic,
          status: b.found && !b.fromOnlineBible && !comments ? "matched" : "warning",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: b.found && b.targetText ? b.targetText : oldTarget,
          ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
          ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
          note: b.found ? b.note : "圣经库未命中，暂保留旧稿经文",
          ...(comments ? { comment: comments } : {}),
        });
        continue;
      }

      if (semantic === "mixed_god_words") {
        const mixedUpdated = updateMixedGodWordsRow({
          oldRow: row,
          baseRow,
          mode,
          dialogueScriptRows,
          scriptCursor,
          catalog,
          rule,
          bodySz: row.cells[2]?.maxSzHalfPt || typo.bodyHalfPt,
          citeSz: typo.citationHalfPt,
          font: typo.fontFamily,
          specialProfiles,
          baseEditorialHint,
        });
        scriptCursor = mixedUpdated.nextScriptCursor;
        previewRows.push({
          rowIndex: i,
          semantic,
          status: mixedUpdated.comment ? "warning" : "matched",
          chinese: oldZh,
          english: oldEn,
          targetBefore: oldTarget,
          targetAfter: mixedUpdated.targetAfter,
          ...(mixedUpdated.targetRuns ? { targetRuns: mixedUpdated.targetRuns } : {}),
          ...(mixedUpdated.chineseAfter ? { chineseAfter: mixedUpdated.chineseAfter } : zhSyncNeeded ? { chineseAfter: baseZh } : {}),
          ...(mixedUpdated.englishAfter ? { englishAfter: mixedUpdated.englishAfter } : enSyncNeeded ? { englishAfter: baseEn } : {}),
          note: mixedUpdated.note,
          ...(mixedUpdated.comment ? { comment: mixedUpdated.comment } : {}),
        });
        continue;
      }

      // Standalone god_words: extract from latest 单篇 cropped by 中英底稿 (effectiveZh / effectiveEn)
      const g = lookupGodWordsInCatalog(effectiveZh, effectiveEn, catalog, rule, specialProfiles);
      const needsReview = g.isTruncatedOrModified || baseHasTruncation || Boolean(baseEditorialHint);
      const mergedComment = [g.comment, baseEditorialHint].filter(Boolean).join("；");
      previewRows.push({
        rowIndex: i,
        semantic,
        status: g.found && !needsReview ? "matched" : "warning",
        chinese: oldZh,
        english: enForDisplay(oldEn, baseEn),
        targetBefore: oldTarget,
        targetAfter: g.found && g.targetText ? g.targetText : oldTarget,
        ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
        ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
        note: g.found ? g.note : "单篇库未命中，暂保留旧稿",
        ...(mergedComment ? { comment: mergedComment } : {}),
      });
      continue;
    }

    // Offline fallback (when cloud catalog is not yet loaded):
    // In Mode B, still check if black dialogue inside mixed_god_words changed in newScriptDoc; preserve blue parts & runs intact
    if (mode === "dialogue_and_scripture" && semantic === "mixed_god_words" && dialogueScriptRows.length > 0) {
      const srcSegs = extractStyledSegmentsFromRow(baseRow || row);
      for (const seg of srcSegs) {
        if (seg.kind === "dialogue" && seg.zhText.trim()) {
          const { span, nextCursor } = alignParagraphToScriptRows(
            seg.zhText,
            seg.enText || "",
            dialogueScriptRows,
            scriptCursor,
          );
          if (span.rows.length > 0) scriptCursor = nextCursor;
        }
      }
    }

    const refreshed =
      semantic === "mixed_god_words"
        ? oldTarget
        : applyArticleTypographyRules(oldTarget, rule, {
            isGodWords: semantic === "god_words",
            isHymnLine: semantic === "hymn_lyrics",
          });
    const extraComments = collectLanguageSpecialComments(`${refreshed} ${effectiveZh} ${effectiveEn}`, rule.langCode, {
      isBible: semantic === "bible",
      isGodWords: semantic === "god_words" || semantic === "mixed_god_words",
      isTruncated: baseHasTruncation,
      customProfiles: specialProfiles,
    });
    const offlineReasons = [
      baseHasTruncation
        ? "中英底稿含省略号截取，加载云端单篇后将按中英底稿自动截取替换"
        : "待加载云端单篇库后自动更新最新蓝色神话/摘自/诗歌/经文",
      baseEditorialHint,
      ...extraComments,
    ].filter(Boolean);

    previewRows.push({
      rowIndex: i,
      semantic,
      status: "warning",
      chinese: oldZh,
      english: enForDisplay(oldEn, baseEn),
      targetBefore: oldTarget,
      targetAfter:
        semantic === "mixed_god_words"
          ? oldTarget
          : applyLanguageSpecialCleanup(refreshed || oldTarget, rule.langCode, {
              isBible: semantic === "bible",
              isGodWords: semantic === "god_words",
            }),
      ...(zhSyncNeeded ? { chineseAfter: baseZh } : {}),
      ...(enSyncNeeded ? { englishAfter: baseEn } : {}),
      note: baseEditorialHint
        ? `已识别底稿修改提示（${baseEditorialHint.slice(0, 36)}），加载云端库后自动对齐更新`
        : "已识别蓝色神话/诗歌/摘自槽位并保留排版（加载单篇库后将自动替换最新译文）",
      comment: offlineReasons.join("；"),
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

interface UpdateMixedGodWordsOpts {
  oldRow: DocxTableRow;
  baseRow?: DocxTableRow;
  mode: TrilingualUpdateInput["mode"];
  dialogueScriptRows: ExtendedScriptRow[];
  scriptCursor: number;
  catalog: LanguageCatalog;
  rule: TrilingualUpdateInput["rule"];
  bodySz: number;
  citeSz: number;
  font: string;
  specialProfiles: LanguageSpecialRuleProfile[];
  baseEditorialHint: string;
}

function updateMixedGodWordsRow(opts: UpdateMixedGodWordsOpts): {
  targetAfter: string;
  targetRuns?: DocxRun[];
  chineseAfter?: string;
  englishAfter?: string;
  nextScriptCursor: number;
  note: string;
  comment?: string;
} {
  const {
    oldRow,
    baseRow,
    mode,
    dialogueScriptRows,
    catalog,
    rule,
    bodySz,
    citeSz,
    font,
    specialProfiles,
    baseEditorialHint,
  } = opts;
  let cursor = opts.scriptCursor;
  const oldTarget = oldRow.cells[2]?.text ?? "";
  const srcSegs = extractStyledSegmentsFromRow(baseRow || oldRow);
  const oldTgtSegs = extractCellStyledSegments(oldRow.cells[2]);

  // Group old target dialogue/idiom segments between god_words_blocks so Mode A keeps human dialogue 100% verbatim
  const oldNarrationChunks: string[] = [];
  const oldGodBlocks = oldTgtSegs.filter((s) => s.kind === "god_words_block");
  let curOldNar = "";
  for (const s of oldTgtSegs) {
    if (s.kind === "god_words_block") {
      oldNarrationChunks.push(curOldNar);
      curOldNar = "";
    } else if (s.kind === "dialogue" || s.kind === "blue_idiom") {
      curOldNar += s.zhText;
    }
  }
  oldNarrationChunks.push(curOldNar);

  const runs: DocxRun[] = [];
  const notes: string[] = [];
  const comments: string[] = [];
  if (baseEditorialHint) comments.push(baseEditorialHint);

  const zhOutParts: string[] = [];
  const enOutParts: string[] = [];
  let dialogueChangedAny = false;
  let godIdx = 0;
  let emittedNarGroup = -1;

  for (let si = 0; si < srcSegs.length; si += 1) {
    const seg = srcSegs[si];

    if (seg.kind === "dialogue" || seg.kind === "blue_idiom") {
      zhOutParts.push(seg.zhText);
      if (seg.enText) enOutParts.push(seg.enText);

      if (emittedNarGroup === godIdx) continue;
      emittedNarGroup = godIdx;
      const oldNar = oldNarrationChunks[godIdx] ?? "";

      if (mode === "dialogue_and_scripture" && dialogueScriptRows.length > 0 && seg.zhText.trim()) {
        const { span, nextCursor } = alignParagraphToScriptRows(
          seg.zhText,
          seg.enText || "",
          dialogueScriptRows,
          cursor,
        );
        if (span.rows.length > 0) {
          cursor = nextCursor;
          const newDlgZh = span.rows.map((r) => r.chinese).join("").trim();
          const newDlgEn = span.rows.map((r) => r.english).join(" ").replace(/\s{2,}/g, " ").trim();
          const newDlgTgt = applyLanguageSpecialCleanup(
            joinTargetParts(span.rows.map((r) => r.targetLanguage), rule),
            rule.langCode,
          );
          if (newDlgTgt && normMatchKey(newDlgTgt) !== normMatchKey(oldNar)) {
            dialogueChangedAny = true;
            const leadWs = /^\s+/.exec(oldNar)?.[0] ?? (runs.length > 0 ? " " : "");
            const trailWs = /\s+$/.exec(oldNar)?.[0] ?? " ";
            runs.push({ text: `${leadWs}${newDlgTgt.trim()}${trailWs}`, bold: false, szHalfPt: bodySz, font });
            notes.push("台词已按新剧本更新");
            if (newDlgZh) zhOutParts[zhOutParts.length - 1] = newDlgZh;
            if (newDlgEn && seg.enText !== undefined) enOutParts[enOutParts.length - 1] = newDlgEn;
            continue;
          }
        }
      }

      if (oldNar) {
        runs.push({ text: oldNar, bold: false, szHalfPt: bodySz, font });
      }
      continue;
    }

    if (seg.kind === "god_words_block") {
      zhOutParts.push(seg.zhText);
      if (seg.enText) enOutParts.push(seg.enText);

      const oldGod = oldGodBlocks[godIdx];
      godIdx += 1;

      const citeRaw = (seg.citationZh || seg.citationEn || "").trim();
      const isBibleBlock =
        Boolean(citeRaw) &&
        !/《话|The Word,\s*Vol/i.test(citeRaw) &&
        /\d+\s*[:：]\s*\d+/.test(citeRaw);

      let updatedBody = "";
      let updatedInlineCite = "";

      if (isBibleBlock) {
        const bRes = lookupBibleInCatalog(
          `${seg.bodyZh || ""} ${citeRaw}`,
          `${seg.bodyEn || ""} ${seg.citationEn || ""}`,
          catalog,
          specialProfiles,
        );
        if (bRes.found && bRes.targetText) {
          updatedBody = stripOuterDoubleQuotes(bRes.targetText).trim();
          if (bRes.targetCitationRef) updatedInlineCite = bRes.targetCitationRef;
          notes.push(bRes.note);
          if (bRes.comment) comments.push(bRes.comment);
        }
      } else {
        const gRes = lookupGodWordsInCatalog(
          seg.bodyZh || "",
          seg.bodyEn || "",
          catalog,
          rule,
          specialProfiles,
        );
        if (gRes.found && gRes.targetText) {
          updatedBody = stripOuterDoubleQuotes(gRes.targetText).trim();
          notes.push(gRes.note);
          if (gRes.comment) comments.push(gRes.comment);
        }
      }

      if (!updatedBody) {
        updatedBody = (oldGod?.bodyZh || "").trim();
      } else {
        updatedBody = normalizeBlockInnerQuotes([updatedBody], rule)[0] ?? updatedBody;
      }

      if (!updatedInlineCite && citeRaw) {
        const fmtCite = formatArticleCitation(citeRaw, "citation", catalog, rule, false);
        updatedInlineCite = fmtCite && !fmtCite.includes("[待") ? fmtCite : (oldGod?.citationZh || "").trim();
      }

      const prefixText =
        oldGod?.prefixZh ??
        (seg.prefixZh?.trim() ? `${rule.doubleOpen}` : rule.doubleOpen);
      const closeQ = rule.doubleClose || "”";
      const pChar = rule.sentencePeriodChar ?? ".";
      const endsQuestionOrBang = /[!?！？…]$/.test(updatedBody);

      let bodyFinal = updatedBody;
      let closingText = closeQ;
      let trailingAfterCite = "";

      if (updatedInlineCite) {
        const keepInsideWithCite = Boolean(rule.periodInsideQuoteNotAfterCitation);
        if (!endsQuestionOrBang) {
          if (keepInsideWithCite) {
            if (!bodyFinal.endsWith(pChar)) bodyFinal = `${bodyFinal}${pChar}`;
          } else {
            bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
            trailingAfterCite = pChar;
          }
        }
        closingText = `${closeQ} `;
      } else if (!endsQuestionOrBang) {
        if (rule.periodMode === "outside") {
          bodyFinal = bodyFinal.replace(new RegExp(`\\${pChar}\\s*$`), "");
          closingText = `${closeQ}${pChar}`;
        } else if (!bodyFinal.endsWith(pChar)) {
          bodyFinal = `${bodyFinal}${pChar}`;
        }
      }

      // Add space after closing/trailing before next human narration when language uses spaces
      const nextNar = oldNarrationChunks[godIdx] ?? "";
      const needTrailSpace = Boolean(nextNar && !/^\s/.test(nextNar) && !/^(?:zh|ja|th|km|lo|my)/i.test(rule.langCode));

      if (prefixText) {
        runs.push({ text: prefixText, color: "0000FF", bold: false, szHalfPt: bodySz, font });
      }
      if (bodyFinal) {
        runs.push({ text: bodyFinal, color: "0000FF", bold: true, szHalfPt: bodySz, font });
      }
      runs.push({
        text: updatedInlineCite ? closingText : `${closingText}${needTrailSpace ? " " : ""}`,
        color: "0000FF",
        bold: false,
        szHalfPt: bodySz,
        font,
      });
      if (updatedInlineCite) {
        runs.push({ text: updatedInlineCite, color: "0000FF", bold: false, szHalfPt: citeSz, font });
        const afterCiteText = `${trailingAfterCite}${needTrailSpace ? " " : ""}`;
        if (afterCiteText) {
          runs.push({ text: afterCiteText, color: "0000FF", bold: false, szHalfPt: bodySz, font });
        }
      }
      continue;
    }

    if (seg.kind === "citation" && seg.citationZh) {
      const fmtCite = formatArticleCitation(seg.citationZh, "citation", catalog, rule, false);
      runs.push({
        text: fmtCite || seg.citationZh,
        color: "0000FF",
        bold: false,
        szHalfPt: citeSz,
        font,
      });
    }
  }

  const targetAfter = applyLanguageSpecialCleanup(
    runs.map((r) => r.text).join("").trim(),
    rule.langCode,
  );
  const unchanged = targetAfter === oldTarget.trim();

  const newZhJoined = zhOutParts.join("").trim();
  const newEnJoined = enOutParts.join(" ").replace(/\s{2,}/g, " ").trim();

  return {
    targetAfter: targetAfter || oldTarget,
    ...(unchanged ? {} : { targetRuns: runs }),
    ...(dialogueChangedAny && newZhJoined ? { chineseAfter: newZhJoined } : {}),
    ...(dialogueChangedAny && newEnJoined ? { englishAfter: newEnJoined } : {}),
    nextScriptCursor: cursor,
    note: notes.length > 0 ? [...new Set(notes)].join(" · ") : unchanged ? "经核对与最新单篇及摘自一致" : "已更新段内蓝色神话与摘自",
    ...(comments.length > 0 ? { comment: [...new Set(comments)].join("；") } : {}),
  };
}
