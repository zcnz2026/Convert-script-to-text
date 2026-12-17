import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
} from "../catalog/special-rules";
import type { RichSheetGrid } from "../catalog/catalog-types";
import { classifyDocxRow } from "../docx/docx-model";
import { formatQuotedBlockLines, stripOuterDoubleQuotes } from "../engine/punctuation";
import { findArticleInCatalog } from "../engine/text-matcher";
import {
  cellHasBlueStyle,
  computeStats,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  isRtlLanguage,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
  lookupHymnLineInCatalog,
} from "./shared-helpers";
import type {
  ExtractScriptureDocInput,
  ExtractScriptureYtbInput,
  WorkflowRowPreview,
  WorkflowRunResult,
} from "./types";

const PURE_HUMAN_HEADING_RE =
  /^(?:【(?:标题字幕|主播|主播\+字幕|主持人|短片旁白|说明)】|重点提要|主播导语|主播结语|祷告|主祷文|大家齐读全能神的话语|基督徒分享认识|合唱神话语诗歌)/;

interface InlineScriptureSegment {
  kind: "quote_with_cite" | "daily_words" | "book_mention" | "bible";
  zh: string;
  en: string;
  citeZh?: string;
}

function extractInlineScriptureSegments(zh: string, en: string): InlineScriptureSegment[] {
  const segs: InlineScriptureSegment[] = [];
  const textZh = (zh || "").trim();
  const textEn = (en || "").trim();

  // Pattern 1: 全能神说：“...”(可选摘自) or 全能神的话：“...”《话...》 (preserve speaker prefix so lookup prepends localized GodSays!)
  const quoteRegex =
    /((?:全能神的话说|全能神的话|全能神说|神话语说|神的话说|神的话|神说|主耶稣说)[：:])\s*“([^”]+)”\s*(《话[^》]+》)?/g;
  for (const m of textZh.matchAll(quoteRegex)) {
    const spkZh = m[1]?.trim() ?? "";
    const qZh = m[2]?.trim() ?? "";
    const cZh = m[3]?.trim() ?? "";
    if (!qZh) continue;
    const enQuoteM =
      /((?:Almighty God says|God says|The Lord Jesus says):\s*)?[“"]([^”"]+)[”"]/i.exec(textEn);
    const spkEn = enQuoteM?.[1]?.trim() || (/全能神/.test(spkZh) ? "Almighty God says:" : "God says:");
    const qEn = enQuoteM?.[2]?.trim() ?? "";
    segs.push({
      kind: "quote_with_cite",
      zh: `${spkZh}“${qZh}”`,
      en: qEn ? `${spkEn} “${qEn}”` : "",
      ...(cZh ? { citeZh: cZh } : {}),
    });
  }

  // Pattern 1b: 《每日神话》：“...” / God's Daily Words: “...”
  if (segs.length === 0) {
    const dailyM = /《每日神话》[：:]\s*“([^”]+)”/.exec(textZh);
    if (dailyM?.[1]) {
      const enDailyM = /God[’']s Daily Words[：:]\s*[“"]([^”"]+)[”"]/i.exec(textEn);
      segs.push({
        kind: "daily_words",
        zh: `“${dailyM[1].trim()}”`,
        en: enDailyM?.[1] ? `“${enDailyM[1].trim()}”` : "",
      });
    }
  }

  // Pattern 2: Mention of 《话在肉身显现》卷X《篇名》 without direct quote
  if (segs.length === 0) {
    const bookMentionM =
      /《话在肉身显现》[卷第一二三四五六七八九\d\s]*《([^》]+)》/.exec(textZh);
    if (bookMentionM) {
      const enTitleM = /“([^”]+)”\s+in\s+Vol\.\s*\d+\s+of\s+The Word Appears in the Flesh/i.exec(
        textEn,
      );
      segs.push({
        kind: "book_mention",
        zh: bookMentionM[1].trim(),
        en: enTitleM?.[1]?.trim() ?? "",
      });
    }
  }

  return segs;
}

export function runExtractScriptureDoc(input: ExtractScriptureDocInput): WorkflowRunResult {
  const { langName, rule, baseDocx, catalog, specialProfiles = [] } = input;
  const previewRows: WorkflowRowPreview[] = [];

  for (let i = 0; i < baseDocx.rows.length; i += 1) {
    const row = baseDocx.rows[i];
    const zh = row.cells[0]?.text ?? "";
    const en = row.cells[1]?.text ?? "";
    const existingTarget = row.cells[2]?.text ?? "";
    const semantic = classifyDocxRow(row);
    const isBlue = cellHasBlueStyle(baseDocx, i, 0);

    // Explicitly skip all pure human headings / narration / titles / prayers
    // (unless it's a mixed_god_words paragraph containing embedded scripture/book citation)
    if (
      !zh.trim() ||
      semantic === "title" ||
      semantic === "author" ||
      semantic === "speaker_heading" ||
      (semantic !== "mixed_god_words" && PURE_HUMAN_HEADING_RE.test(zh.trim()))
    ) {
      previewRows.push({
        rowIndex: i,
        semantic,
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: "",
        note: "标题/主播/人话段落，已跳过留空交由 GS 翻译",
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
        note: "省略号行",
      });
      continue;
    }

    if (semantic === "citation") {
      const prevSem = i > 0 ? classifyDocxRow(baseDocx.rows[i - 1]) : "dialogue";
      const isDash =
        prevSem === "god_words" ||
        prevSem === "hymn_lyrics" ||
        prevSem === "ellipsis" ||
        /^(?:——|—|–|─|-)/.test(zh.trim());
      const citeOut = formatArticleCitation(zh || en, prevSem, catalog, rule, isDash);
      const hitCatalog = catalog ? Boolean(findArticleInCatalog(catalog.articles, zh || en, zh, en)) : false;
      previewRows.push({
        rowIndex: i,
        semantic,
        status: hitCatalog ? "matched" : catalog ? "warning" : "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: hitCatalog ? citeOut : existingTarget,
        note: hitCatalog
          ? "已从摘自表提取对应外文摘自"
          : catalog
            ? "摘自表未命中该篇目"
            : "需加载语种摘自汇总表提取外文摘自",
        ...(hitCatalog ? {} : { comment: "请从语种总表核对摘自译文" }),
      });
      continue;
    }

    if (semantic === "bible") {
      const b = catalog ? lookupBibleInCatalog(zh, en, catalog, specialProfiles) : null;
      const outBible = b?.found
        ? applyLanguageSpecialCleanup(b.targetText, rule.langCode, { isBible: true })
        : existingTarget;
      const comments = b?.comment
        ? [b.comment]
        : collectLanguageSpecialComments(`${outBible} ${zh} ${en}`, rule.langCode, {
            isBible: true,
            customProfiles: specialProfiles,
          });
      previewRows.push({
        rowIndex: i,
        semantic,
        status: b?.found ? (b.fromOnlineBible ? "warning" : "matched") : "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: outBible,
        note: b?.found ? b.note : "需从圣经库查找外文经文",
        ...(comments.length > 0
          ? { comment: comments.join("；") }
          : !b?.found
            ? { comment: "待从本语种圣经库提取对应章节经文" }
            : {}),
      });
      continue;
    }

    if (semantic === "hymn_lyrics" || (semantic === "god_words" && isBlue && !zh.startsWith("“") && !/(?:全能神说|神说)/.test(zh))) {
      // Lyrics or standalone hymn/book quote block
      if (catalog) {
        const h = lookupHymnLineInCatalog(zh, en, catalog, rule);
        if (h.found) {
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "matched",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: h.targetText,
            note: h.note,
          });
          continue;
        }
        const g = lookupGodWordsInCatalog(zh, en, catalog, rule, specialProfiles);
        previewRows.push({
          rowIndex: i,
          semantic,
          status: g.found ? (g.isTruncatedOrModified ? "warning" : "matched") : "missing",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: g.found ? g.targetText : existingTarget,
          note: g.found ? g.note : "单篇库未命中（可能该语种尚未翻译，留空交 GS）",
          ...(g.comment ? { comment: g.comment } : {}),
        });
        continue;
      }

      previewRows.push({
        rowIndex: i,
        semantic,
        status: "missing",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note: "已识别为待摘神话/诗歌正文（需加载单篇库填充第3列）",
        comment: "待加载云端单篇库提取此段外文",
      });
      continue;
    }

    // Check for pure God's words or mixed paragraph containing embedded God's words / book titles
    if (semantic === "god_words" || semantic === "mixed_god_words" || /(?:全能神说|神说|主耶稣说|《话在肉身显现》|《每日神话》)/.test(zh)) {
      const inlineSegs = extractInlineScriptureSegments(zh, en);

      if (semantic === "god_words" && (zh.trim().startsWith("“") || /^(?:全能神说|神说|主耶稣说)[：:]/.test(zh.trim()))) {
        if (catalog) {
          const nextRow = i + 1 < baseDocx.rows.length ? baseDocx.rows[i + 1] : undefined;
          const nextCiteHint =
            nextRow && classifyDocxRow(nextRow) === "citation"
              ? `${nextRow.cells[0]?.text ?? ""} ${nextRow.cells[1]?.text ?? ""}`.trim() || undefined
              : undefined;
          const g = lookupGodWordsInCatalog(zh, en, catalog, rule, specialProfiles, nextCiteHint);
          previewRows.push({
            rowIndex: i,
            semantic,
            status: g.found ? (g.isTruncatedOrModified ? "warning" : "matched") : "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: g.found ? g.targetText : existingTarget,
            note: g.note,
            ...(g.comment ? { comment: g.comment } : {}),
          });
        } else {
          previewRows.push({
            rowIndex: i,
            semantic,
            status: "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: "已识别为待摘神话引语（需加载单篇库填充第3列）",
          });
        }
        continue;
      }

      if (inlineSegs.length > 0) {
        if (catalog) {
          const extractedParts: string[] = [];
          let missingAny = false;
          for (const seg of inlineSegs) {
            if (seg.kind === "book_mention") {
              const cat = findArticleInCatalog(catalog.articles, seg.zh, seg.zh, seg.en);
              if (cat?.targetTitle) {
                extractedParts.push(`${rule.doubleOpen}${cat.targetTitle}${rule.doubleClose}`);
              } else {
                missingAny = true;
              }
            } else if (seg.kind === "daily_words") {
              const g = lookupGodWordsInCatalog(seg.zh, seg.en, catalog, rule, specialProfiles);
              const dailyHeader =
                catalog.commonFixedTerms.get("每日神话") ||
                catalog.commonFixedTerms.get("《每日神话》") ||
                "";
              if (g.found && g.targetText) {
                extractedParts.push(dailyHeader ? `${dailyHeader}\n${g.targetText}` : g.targetText);
              } else {
                missingAny = true;
              }
            } else {
              const g = lookupGodWordsInCatalog(seg.zh, seg.en, catalog, rule, specialProfiles, seg.citeZh || undefined);
              if (g.found && g.targetText) {
                const citeSuffix = seg.citeZh
                  ? ` ${formatArticleCitation(seg.citeZh, "citation", catalog, rule, false)}`
                  : "";
                extractedParts.push(`${g.targetText}${citeSuffix}`);
              } else {
                missingAny = true;
              }
            }
          }
          previewRows.push({
            rowIndex: i,
            semantic: "mixed_god_words",
            status: extractedParts.length > 0 ? (missingAny ? "warning" : "matched") : "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: extractedParts.join(" "),
            note: `已跳过人话，仅提取句中 ${inlineSegs.length} 处神话/篇目引用`,
            ...(missingAny ? { comment: "部分句中神话引用未在单篇库命中，请人工核对" } : {}),
          });
        } else {
          previewRows.push({
            rowIndex: i,
            semantic: "mixed_god_words",
            status: "missing",
            chinese: zh,
            english: en,
            targetBefore: existingTarget,
            targetAfter: existingTarget,
            note: `已检出人话中嵌套 ${inlineSegs.length} 处神话/篇目引用（加载单篇库后将只摘取该部分）`,
          });
        }
        continue;
      }
    }

    // Pure human narration / testimony dialogue -> SKIP!
    previewRows.push({
      rowIndex: i,
      semantic: "dialogue",
      status: "skipped",
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: "",
      note: "纯人话段落，不摘取（留空交由 GS 翻译）",
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "extract-scripture",
      title: baseDocx.topParagraphs[0] || "交通/报道摘神话结果",
      langName,
      modeLabel: catalog
        ? "摘神话/圣经 · 交通或报道 Word（已加载单篇库）"
        : "摘神话/圣经 · 交通或报道 Word（仅识别槽位）",
      rows: previewRows,
      stats: computeStats(previewRows),
      sourceDocx: baseDocx,
      isRtl: isRtlLanguage(rule),
    },
    rule,
  );
}

function extractChineseCitationFromYtb(zhCell: string): string {
  const m = /(?:——)?(《话[^》]+》)/.exec(zhCell || "");
  return m ? m[1] : "";
}

function normalizeGridToStrings(grid: string[][] | RichSheetGrid): string[][] {
  return grid.map((row) =>
    row.map((cell) => (typeof cell === "string" ? cell : cell?.text ?? "")),
  );
}

export function runExtractScriptureYtb(input: ExtractScriptureYtbInput): WorkflowRunResult {
  const { langName, rule, catalog, specialProfiles = [] } = input;
  const grid = normalizeGridToStrings(input.grid);

  // Locate header row containing 中文 / 英文最终版
  let headerIdx = 0;
  let colZh = 2;
  let colEn = 3;
  let colTarget = 10;

  for (let r = 0; r < Math.min(10, grid.length); r += 1) {
    const hdr = (grid[r] || []).map((c) => c.trim());
    const idxZh = hdr.findIndex((h) => h === "中文" || /^chinese$/i.test(h));
    const idxEn = hdr.findIndex((h) => h.includes("英文") || /^english/i.test(h));
    if (idxZh >= 0 && idxEn >= 0) {
      headerIdx = r;
      colZh = idxZh;
      colEn = idxEn;
      const idxTgt = hdr.findIndex((h) => /外文|目标|译文|一道|波兰|越语/.test(h) && !h.includes("摘自"));
      if (idxTgt >= 0) colTarget = idxTgt;
      break;
    }
  }

  const previewRows: WorkflowRowPreview[] = [];
  const outRows = grid.map((r) => [...r]);

  for (let r = headerIdx + 1; r < grid.length; r += 1) {
    const row = grid[r] || [];
    const zh = (row[colZh] ?? "").trim();
    const en = (row[colEn] ?? "").trim();
    const existingTarget = (row[colTarget] ?? "").trim();
    if (!zh && !en) continue;

    // Skip batch section header rows like "第十五批神话选段"
    if (/第.{1,5}批神话选段/.test(zh) && !en) {
      previewRows.push({
        rowIndex: r,
        semantic: "ytb_row",
        status: "skipped",
        chinese: zh,
        english: en,
        targetBefore: existingTarget,
        targetAfter: existingTarget,
        note: "批次分组标题行",
      });
      continue;
    }

    const zhCite = extractChineseCitationFromYtb(zh);
    const bodyZh = zh.replace(/^[^：“"]+[：:]\s*/, "").replace(/——?《[^》]+》\s*$/, "").trim();
    const bodyEn = en.replace(/^[^:"]+?:\s*/, "").replace(/\([^)]*\)\s*$/, "").trim();

    if (catalog) {
      const m = lookupGodWordsInCatalog(bodyZh, bodyEn, catalog, rule, specialProfiles, zhCite || undefined);
      const targetCite = formatArticleCitation(zhCite, "god_words", catalog, rule, false);
      if (m.found && m.targetText) {
        const prefix = catalog.godSaysText || "Almighty God says:";
        const rawBody = stripOuterDoubleQuotes(
          m.targetText.replace(new RegExp(`^${prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*`, "i"), ""),
        );
        const formattedQuote =
          formatQuotedBlockLines([rawBody], rule, true, Boolean(targetCite))[0] ?? rawBody;
        const formatted = [prefix.trim(), formattedQuote, targetCite].filter(Boolean).join("\n");
        while (outRows[r].length <= colTarget) outRows[r].push("");
        outRows[r][colTarget] = formatted;
        previewRows.push({
          rowIndex: r,
          semantic: "ytb_row",
          status: "matched",
          chinese: zh,
          english: en,
          targetBefore: existingTarget,
          targetAfter: formatted,
          note: `${m.note}，并按${rule.langName}规则拼装`,
        });
        continue;
      }
    }

    // Offline template formatting preview when catalog is not yet loaded
    const previewCite = zhCite ? formatArticleCitation(zhCite, "god_words", undefined, rule, false) : "";
    previewRows.push({
      rowIndex: r,
      semantic: "ytb_row",
      status: existingTarget ? "warning" : "missing",
      chinese: zh,
      english: en,
      targetBefore: existingTarget,
      targetAfter: existingTarget || (previewCite ? `[待补单篇正文] ${previewCite}` : ""),
      note: zhCite
        ? `已提取中文摘自「${zhCite}」，加载语种单篇库后即可自动填充外文`
        : "未检测到中文摘自标记",
    });
  }

  return finalizeAndSelfCheckWorkflowResult(
    {
      workflowId: "extract-scripture",
      title: "YTB 神话选段批量提取",
      langName,
      modeLabel: catalog ? "摘神话/圣经 · YTB 选段表（已加载单篇库）" : "摘神话/圣经 · YTB 选段表（离线识别）",
      rows: previewRows,
      stats: computeStats(previewRows),
      ytbRows: outRows,
      ytbTargetColIndex: colTarget,
      isRtl: isRtlLanguage(rule),
    },
    rule,
  );
}
