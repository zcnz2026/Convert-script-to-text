import { type DocxCell, type DocxRun, isBlueColor } from "../docx/docx-model";
import type { WorkflowRowPreview, WorkflowRowStatus, WorkflowRunResult } from "../workflows/types";
import { icons } from "./icons";
import { store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const SEMANTIC_LABEL: Record<string, string> = {
  title: "标题",
  author: "作者",
  ellipsis: "省略号",
  citation: "摘自",
  hymn_title: "歌名",
  hymn_lyrics: "诗歌",
  god_words: "神话",
  bible: "经文",
  mixed_god_words: "含神话",
  speaker_heading: "标题/主播",
  dialogue: "台词/人话",
  ytb_row: "选段",
};

const STATUS_LABEL: Record<WorkflowRowStatus, string> = {
  matched: "已匹配",
  warning: "需核对",
  missing: "缺失",
  skipped: "跳过",
};

function matchesFilter(row: WorkflowRowPreview): boolean {
  if (store.statusFilter === "commented") {
    if (!row.comment?.trim()) return false;
  } else if (store.statusFilter !== "all" && row.status !== store.statusFilter) {
    return false;
  }
  const q = store.searchText.trim().toLowerCase();
  if (!q) return true;
  return (
    row.chinese.toLowerCase().includes(q) ||
    row.english.toLowerCase().includes(q) ||
    row.targetAfter.toLowerCase().includes(q) ||
    row.note.toLowerCase().includes(q) ||
    (row.comment ?? "").toLowerCase().includes(q)
  );
}

const PLACEHOLDER_RE = /(\[待[^\]]+\])/g;

function renderTextWithPlaceholders(text: string, cls: string): string {
  const parts = (text || "").split(PLACEHOLDER_RE);
  return parts
    .map((part) => {
      if (!part) return "";
      if (/^\[待[^\]]+\]$/.test(part)) {
        return `<span class="run-placeholder">${esc(part)}</span>`;
      }
      return cls ? `<span class="${cls}">${esc(part)}</span>` : esc(part);
    })
    .join("");
}

function renderRichRunsHtml(
  runs: DocxRun[] | undefined,
  fallbackText: string,
  citeThresholdHalfPt = 22,
): string {
  if (!runs || runs.length === 0) {
    if (!fallbackText) return `<span class="field-hint">（空）</span>`;
    return renderTextWithPlaceholders(fallbackText, "");
  }

  return runs
    .map((r) => {
      const classes: string[] = [];
      if (isBlueColor(r.color)) classes.push("run-blue");
      if (r.bold) classes.push("run-bold");
      if (r.szHalfPt !== undefined && r.szHalfPt <= citeThresholdHalfPt) classes.push("run-cite");
      return renderTextWithPlaceholders(r.text, classes.join(" "));
    })
    .join("");
}

function flattenCellRuns(cell: DocxCell | undefined): DocxRun[] | undefined {
  if (!cell || cell.paragraphs.length === 0) return undefined;
  const flat: DocxRun[] = [];
  cell.paragraphs.forEach((p, idx) => {
    if (idx > 0 && flat.length > 0) flat.push({ text: "\n" });
    flat.push(...p.runs);
  });
  return flat.length > 0 ? flat : undefined;
}

export function renderPreviewStage(
  container: HTMLElement,
  actions: {
    onChangeFilter: (f: typeof store.statusFilter) => void;
    onChangeSearch: (q: string) => void;
    onEditTargetCell: (rowIndex: number, newVal: string) => void;
    onExportResult: (result: WorkflowRunResult) => void;
  },
): void {
  const result = store.resultsByTab[store.activeTab];
  const progressBannerHtml = store.busy
    ? `
      <div class="stage-progress-banner" role="progressbar" aria-valuenow="${store.progressPercent}" aria-valuemin="0" aria-valuemax="100" aria-label="实时云端拉取与整理进度">
        <div class="stage-progress-top">
          <span class="stage-progress-title">${esc(store.progressLabel || "正在实时从云端拉取最新资料并整理...")}</span>
          <span class="stage-progress-pct">${store.progressPercent}%</span>
        </div>
        <div class="stage-progress-track">
          <div class="stage-progress-fill" style="inline-size:${store.progressPercent}%;"></div>
        </div>
      </div>
    `
    : "";

  if (!result) {
    container.innerHTML = `
      <section class="inspector-stage" style="align-items:center;justify-content:center;padding:2rem;text-align:center;">
        <div style="max-inline-size:480px;inline-size:100%;">
          ${
            store.busy
              ? progressBannerHtml
              : `
                <h2 class="section-heading" style="margin-block-end:0.5rem;">准备就绪</h2>
                <p class="field-hint" style="font-size:0.9rem;line-height:1.6;">
                  请在左侧选择目标语种并导入对应的剧本表格与 Word 底稿。每次点击「开始执行整理」均会实时从云端拉取最新表格与单篇文档（不使用旧缓存），并展示实时进度百分比、三语富文本对照与 Word 批注。
                </p>
              `
          }
        </div>
      </section>
    `;
    return;
  }

  const filtered = result.rows.filter(matchesFilter);
  const s = result.stats;
  const isTwoColZhEn = Boolean(result.keepTwoColumns);
  const zhLocked =
    result.columnScope === "target_only" ||
    result.columnScope === "en_target" ||
    result.columnScope === "en_only";
  const enLocked = result.columnScope === "target_only";
  const exportLabel = result.sourceDocx
    ? isTwoColZhEn
      ? "导出中英 Word (.docx)"
      : "导出三语 Word (.docx)"
    : "导出选段表格 (.xlsx)";

  container.innerHTML = `
    <section class="inspector-stage">
      ${progressBannerHtml}
      <div class="inspector-header" style="padding-bottom:0.65rem;">
        <div>
          <h2 class="section-heading">${esc(result.title)}</h2>
          <div class="field-hint">${esc(result.modeLabel)} · 语种：${esc(result.langName)}</div>
        </div>
        <div style="display:flex;gap:0.5rem;align-items:center;">
          <button type="button" id="btn-export-result" class="btn btn-primary">
            ${icons.download} ${esc(exportLabel)}
          </button>
        </div>
      </div>

      <div class="inspector-toolbar">
        <div class="segmented-group" role="group" aria-label="状态筛选">
          <button type="button" class="seg-option" data-filter="all" aria-pressed="${store.statusFilter === "all"}">全部 (${s.totalRows})</button>
          <button type="button" class="seg-option" data-filter="matched" aria-pressed="${store.statusFilter === "matched"}">已匹配 (${s.matchedCount})</button>
          <button type="button" class="seg-option" data-filter="warning" aria-pressed="${store.statusFilter === "warning"}">需核对 (${s.warningCount})</button>
          <button type="button" class="seg-option" data-filter="missing" aria-pressed="${store.statusFilter === "missing"}">缺失 (${s.missingCount})</button>
          <button type="button" class="seg-option" data-filter="skipped" aria-pressed="${store.statusFilter === "skipped"}">跳过 (${s.skippedCount})</button>
          <button type="button" class="seg-option" data-filter="commented" aria-pressed="${store.statusFilter === "commented"}">带批注 (${s.commentCount})</button>
        </div>
        <div style="min-width:220px;">
          <input
            type="search"
            id="input-preview-search"
            class="text-input"
            placeholder="搜索中文 / 英文 / 外文 / 批注..."
            value="${esc(store.searchText)}"
          />
        </div>
      </div>

      <div class="table-wrapper">
        <table class="data-table">
          <thead>
            <tr>
              <th style="width:42px;">行</th>
              <th style="width:66px;">类型</th>
              <th style="width:62px;">状态</th>
              <th style="width:${isTwoColZhEn ? "38%" : "26%"};">中文${zhLocked ? "（锁定不更）" : ""}</th>
              ${isTwoColZhEn ? "" : `<th style="width:26%;">英文${enLocked ? "（锁定不更）" : ""}</th>`}
              <th style="width:${isTwoColZhEn ? "42%" : "30%"};">${isTwoColZhEn ? "英文输出（完整富文本 · 双击可微调）" : "外文输出（完整富文本 · 双击可微调）"}</th>
              <th>说明 / Word 批注</th>
            </tr>
          </thead>
          <tbody>
            ${filtered
              .map((r) => {
                const cellCls =
                  r.status === "matched"
                    ? "cell-matched"
                    : r.status === "warning"
                      ? "cell-warning"
                      : r.status === "missing"
                        ? "cell-missing"
                        : "";
                const statusCls = `status-text-${r.status}`;
                const dirAttr = result.isRtl ? ` dir="rtl"` : "";
                const srcRow = result.sourceDocx?.rows[r.rowIndex];
                const zhRuns = !r.chineseAfter ? flattenCellRuns(srcRow?.cells[0]) : undefined;
                const enRuns = !r.englishAfter ? flattenCellRuns(srcRow?.cells[1]) : undefined;
                const zhText = r.chineseAfter ?? r.chinese;
                const enText = r.englishAfter ?? r.english;
                const targetHtml = renderRichRunsHtml(
                  r.targetRuns,
                  r.targetAfter,
                  result.langName.includes("泰") ? 28 : 22,
                );

                return `
                  <tr data-preview-row="${r.rowIndex}">
                    <td style="font-variant-numeric:tabular-nums;">${r.rowIndex + 1}</td>
                    <td><span class="field-hint">${esc(SEMANTIC_LABEL[r.semantic] || r.semantic)}</span></td>
                    <td class="${cellCls}"><span class="${statusCls}">${esc(STATUS_LABEL[r.status])}</span></td>
                    <td>
                      <div class="rich-cell-body">${renderRichRunsHtml(zhRuns, zhText)}</div>
                      ${r.chineseAfter ? `<div class="field-hint" style="text-decoration:line-through;">${esc(r.chinese.slice(0, 80))}</div>` : ""}
                    </td>
                    ${
                      isTwoColZhEn
                        ? ""
                        : `
                          <td>
                            <div class="rich-cell-body">${renderRichRunsHtml(enRuns, enText)}</div>
                            ${r.englishAfter ? `<div class="field-hint" style="text-decoration:line-through;">${esc(r.english.slice(0, 80))}</div>` : ""}
                          </td>
                        `
                    }
                    <td class="${cellCls}">
                      <div class="rich-target-wrap" data-row-wrap="${r.rowIndex}">
                        <div class="rich-cell-body rich-target-preview" data-row-idx="${r.rowIndex}"${dirAttr} title="双击即可编辑该段外文">${targetHtml}</div>
                        <div class="rich-target-toolbar">
                          <button type="button" class="btn btn-compact btn-toggle-edit" data-row-idx="${r.rowIndex}">微调</button>
                        </div>
                      </div>
                    </td>
                    <td>
                      <div style="font-size:0.8rem;line-height:1.45;">${esc(r.note)}</div>
                      ${
                        r.comment
                          ? `<div class="status-text-warning" style="margin-top:0.25rem;line-height:1.4;">批注：${esc(r.comment)}</div>`
                          : ""
                      }
                    </td>
                  </tr>
                `;
              })
              .join("")}
          </tbody>
        </table>
      </div>
    </section>
  `;

  container.querySelectorAll<HTMLButtonElement>("[data-filter]").forEach((btn) => {
    btn.addEventListener("click", () => {
      actions.onChangeFilter(btn.dataset.filter as typeof store.statusFilter);
    });
  });

  container.querySelector<HTMLInputElement>("#input-preview-search")?.addEventListener("input", (e) => {
    actions.onChangeSearch((e.target as HTMLInputElement).value);
  });

  const enterEditMode = (rowIdx: number) => {
    const wrap = container.querySelector<HTMLElement>(`[data-row-wrap="${rowIdx}"]`);
    const rowObj = result.rows.find((x) => x.rowIndex === rowIdx);
    if (!wrap || !rowObj) return;
    if (wrap.querySelector("textarea")) return;

    const dirAttr = result.isRtl ? ` dir="rtl"` : "";
    wrap.innerHTML = `
      <textarea class="text-area inline-target-editor-auto"${dirAttr}>${esc(rowObj.targetAfter)}</textarea>
      <div class="rich-target-toolbar">
        <button type="button" class="btn btn-compact btn-primary btn-done-edit">完成</button>
      </div>
    `;
    const ta = wrap.querySelector<HTMLTextAreaElement>("textarea")!;
    const fitHeight = () => {
      ta.style.height = "auto";
      ta.style.height = `${Math.max(68, ta.scrollHeight + 4)}px`;
    };
    fitHeight();
    ta.focus();
    ta.addEventListener("input", fitHeight);

    const commitAndExit = () => {
      const nextVal = ta.value;
      actions.onEditTargetCell(rowIdx, nextVal);
      const updatedHtml = renderRichRunsHtml(
        rowObj.targetRuns,
        rowObj.targetAfter,
        result.langName.includes("泰") ? 28 : 22,
      );
      wrap.innerHTML = `
        <div class="rich-cell-body rich-target-preview" data-row-idx="${rowIdx}"${dirAttr} title="双击即可编辑该段外文">${updatedHtml}</div>
        <div class="rich-target-toolbar">
          <button type="button" class="btn btn-compact btn-toggle-edit" data-row-idx="${rowIdx}">微调</button>
        </div>
      `;
      wireTargetCellWrap(wrap, rowIdx);
    };

    wrap.querySelector<HTMLButtonElement>(".btn-done-edit")?.addEventListener("click", commitAndExit);
    ta.addEventListener("blur", (ev) => {
      const rel = ev.relatedTarget as HTMLElement | null;
      if (rel && wrap.contains(rel)) return;
      commitAndExit();
    });
  };

  const wireTargetCellWrap = (wrap: HTMLElement, rowIdx: number) => {
    wrap.querySelector<HTMLElement>(".rich-target-preview")?.addEventListener("dblclick", () => {
      enterEditMode(rowIdx);
    });
    wrap.querySelector<HTMLButtonElement>(".btn-toggle-edit")?.addEventListener("click", () => {
      enterEditMode(rowIdx);
    });
  };

  container.querySelectorAll<HTMLElement>("[data-row-wrap]").forEach((wrap) => {
    const idx = Number.parseInt(wrap.dataset.rowWrap || "-1", 10);
    if (idx >= 0) wireTargetCellWrap(wrap, idx);
  });

  container.querySelector<HTMLButtonElement>("#btn-export-result")?.addEventListener("click", () => {
    actions.onExportResult(result);
  });
}
