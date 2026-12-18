import type {
  HandoffBatchRunResult,
  HandoffEvaluatedRow,
  HandoffGeneratedWorkbook,
} from "../workflows/handoff-extract";
import type { WorkflowRowStatus } from "../workflows/types";
import { type RichScriptCell, isBlueHex, isGreenFillHex, isRedHex } from "../xlsx/handoff-xlsx";
import { icons } from "./icons";
import { store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const STATUS_LABEL: Record<WorkflowRowStatus, string> = {
  matched: "已摘取",
  warning: "需核对",
  missing: "未命中",
  skipped: "不处理",
};

const PLACEHOLDER_RE = /(\[待[^\]]+\])/g;

function renderTextWithPlaceholders(text: string, cls = ""): string {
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

function renderScriptRichCellHtml(cell: RichScriptCell | undefined): string {
  if (!cell || !cell.text) return `<span class="field-hint">—</span>`;
  if (cell.runs && cell.runs.length > 0) {
    return cell.runs
      .map((r) => {
        const cls: string[] = [];
        if (isBlueHex(r.colorHex)) cls.push("run-blue");
        if (r.bold) cls.push("run-bold");
        return renderTextWithPlaceholders(r.text, cls.join(" "));
      })
      .join("");
  }
  const cls: string[] = [];
  if (isBlueHex(cell.fontColorHex)) cls.push("run-blue");
  if (isRedHex(cell.fontColorHex) || cell.bold) cls.push("run-bold");
  return renderTextWithPlaceholders(cell.text, cls.join(" "));
}

export interface HandoffStageActions {
  onSelectWorkbook: (key: string) => void;
  onToggleShowAllRows: (showAll: boolean) => void;
  onChangeSearch: (q: string) => void;
  onChangeDriveFolderUrl: (url: string) => void;
  onEditWorkbookNote: (wbKey: string, rowIndex: number, newNote: string) => void;
  onDownloadSingleXlsx: (wb: HandoffGeneratedWorkbook) => void;
  onDownloadAllZip: (batch: HandoffBatchRunResult) => void;
  onDeliverToDriveFolder: (workbooks: HandoffGeneratedWorkbook[], folderUrl: string) => void;
}

export function renderHandoffStage(
  container: HTMLElement,
  actions: HandoffStageActions,
): void {
  const batch = store.hoBatchResult;
  const progressBannerHtml = store.busy
    ? `
      <div class="stage-progress-banner" role="progressbar" aria-valuenow="${store.progressPercent}" aria-valuemin="0" aria-valuemax="100" aria-label="送翻摘内容处理进度">
        <div class="stage-progress-top">
          <span class="stage-progress-title">${esc(store.progressLabel || "正在实时拉取各语系资料并批量生成送翻表格...")}</span>
          <span class="stage-progress-pct">${store.progressPercent}%</span>
        </div>
        <div class="stage-progress-track">
          <div class="stage-progress-fill" style="inline-size:${store.progressPercent}%;"></div>
        </div>
      </div>
    `
    : "";

  if (!batch || batch.workbooks.length === 0) {
    container.innerHTML = `
      <section class="inspector-stage" style="align-items:center;justify-content:center;padding:2rem;text-align:center;">
        <div style="max-inline-size:540px;inline-size:100%;">
          ${
            store.busy
              ? progressBannerHtml
              : `
                <h2 class="section-heading" style="margin-block-end:0.6rem;">5. 送翻摘内容（多剧本 × 多语系矩阵交付）</h2>
                <p class="field-hint" style="font-size:0.88rem;line-height:1.68;text-align:left;">
                  1. 在左侧<strong>批量导入 1～N 份中英源剧本</strong>（自动读取 <code>Script</code> 工作表、<code>H1</code> 翻译时长与 <code>F3</code> 英文标题），并<strong>勾选 1～M 个目标语系</strong>。<br/>
                  2. 自动跳过 <code>G</code> 列标有 <code>No need to translate</code> 的整段免翻行；仅对<strong>含局部蓝字</strong>（俗语、撒但毒素、神话、经文、诗歌，支持半句/分句严格对齐中文截取）与<strong>第 5 行特殊代讲字幕</strong>提取目标语对应内容。<br/>
                  3. <strong>保留 <code>H</code> 列原有英文提示</strong>（如 <code>Only translate the parts in black text.</code>）并换行附上摘取结果，自动套入对应语系送翻模版并按 <code>语系前缀 英文标题-日期 (时长)</code> 命名，支持<strong>本地导出 (.xlsx / .zip)</strong> 或<strong>一键生成到指定 Google 云端文件夹</strong>。
                </p>
              `
          }
        </div>
      </section>
    `;
    return;
  }

  const activeWb =
    batch.workbooks.find((w) => w.key === store.hoActiveWorkbookKey) ?? batch.workbooks[0];

  const totalMatched = batch.workbooks.reduce((acc, w) => acc + w.stats.matchedCount, 0);
  const totalAttention = batch.workbooks.reduce(
    (acc, w) => acc + w.stats.warningCount + w.stats.missingCount,
    0,
  );
  const uniqueScriptsCount = new Set(batch.workbooks.map((w) => w.scriptId)).size;
  const uniqueLangsCount = new Set(batch.workbooks.map((w) => w.langCode)).size;

  const evalByRowIndex = new Map<number, HandoffEvaluatedRow>();
  for (const er of activeWb.evaluatedRows) {
    evalByRowIndex.set(er.rowIndex, er);
  }

  const totalScriptDataRows = Math.max(0, activeWb.sourceScript.rows.length - 2);
  const q = store.searchText.trim().toLowerCase();

  interface DisplayRow {
    rowIndex: number;
    excelRow: number;
    lineNo: string;
    typeLabel: string;
    status: WorkflowRowStatus;
    eCell?: RichScriptCell;
    fCell?: RichScriptCell;
    gText: string;
    noteText: string;
    originalNote: string;
    sourceInfo: string;
    isGreen: boolean;
  }

  const displayRows: DisplayRow[] = [];
  if (store.hoShowAllRows) {
    for (let rIdx = 2; rIdx < activeWb.sourceScript.rows.length; rIdx += 1) {
      const r = activeWb.sourceScript.rows[rIdx] || [];
      const er = evalByRowIndex.get(rIdx);
      const lineNo = (r[0]?.text ?? "").trim();
      const gText = (r[6]?.text ?? "").trim();
      const noteText = activeWb.updatedNotesByRowIndex.get(rIdx) ?? (r[7]?.text ?? "");
      const isNoTrans = /no\s+need\s+to\s+translate/i.test(gText);
      const typeLabel = er
        ? er.kind === "proxy_template"
          ? "特殊代讲"
          : "局部蓝字"
        : isNoTrans
          ? "免翻跳过"
          : "普通行";
      const status: WorkflowRowStatus = er ? er.status : "skipped";
      const sourceInfo = er
        ? er.sourceSummary
        : isNoTrans
          ? "G 列 No need to translate（保持不动）"
          : (r[9]?.text ?? "");
      displayRows.push({
        rowIndex: rIdx,
        excelRow: rIdx + 1,
        lineNo,
        typeLabel,
        status,
        eCell: r[4],
        fCell: r[5],
        gText,
        noteText,
        originalNote: r[7]?.text ?? "",
        sourceInfo,
        isGreen: r.slice(0, 10).some((c) => isGreenFillHex(c?.fillColorHex)),
      });
    }
  } else {
    for (const er of activeWb.evaluatedRows) {
      const r = activeWb.sourceScript.rows[er.rowIndex] || [];
      displayRows.push({
        rowIndex: er.rowIndex,
        excelRow: er.excelRowNumber,
        lineNo: er.lineNumber,
        typeLabel: er.kind === "proxy_template" ? "特殊代讲" : "局部蓝字",
        status: er.status,
        eCell: r[4],
        fCell: r[5],
        gText: (r[6]?.text ?? "").trim(),
        noteText: activeWb.updatedNotesByRowIndex.get(er.rowIndex) ?? er.noteAfter,
        originalNote: er.originalNote,
        sourceInfo: er.sourceSummary,
        isGreen: r.slice(0, 10).some((c) => isGreenFillHex(c?.fillColorHex)),
      });
    }
  }

  const filteredRows = q
    ? displayRows.filter(
        (dr) =>
          (dr.eCell?.text ?? "").toLowerCase().includes(q) ||
          (dr.fCell?.text ?? "").toLowerCase().includes(q) ||
          dr.noteText.toLowerCase().includes(q) ||
          dr.sourceInfo.toLowerCase().includes(q) ||
          dr.lineNo.toLowerCase().includes(q),
      )
    : displayRows;

  container.innerHTML = `
    <section class="inspector-stage">
      ${progressBannerHtml}

      <div class="inspector-header" style="padding-bottom:0.65rem;flex-wrap:wrap;gap:0.6rem;">
        <div>
          <h2 class="section-heading" style="margin:0;">
            送翻摘内容交付台（${uniqueScriptsCount} 篇 × ${uniqueLangsCount} 语系 = ${batch.workbooks.length} 份送翻表格）
          </h2>
          <div class="field-hint">
            共摘取命中 <strong>${totalMatched}</strong> 行 · 需核对/补齐 <strong>${totalAttention}</strong> 行
          </div>
        </div>
        <div style="display:flex;flex-wrap:wrap;gap:0.45rem;align-items:center;">
          <button type="button" id="btn-ho-dl-current" class="btn" ${store.busy ? "disabled" : ""}>
            ${icons.download} 导出当前表 (.xlsx)
          </button>
          <button type="button" id="btn-ho-dl-zip" class="btn btn-primary" ${store.busy ? "disabled" : ""}>
            ${icons.download} 一键导出全部 ${batch.workbooks.length} 份 (.zip)
          </button>
        </div>
      </div>

      <div style="display:flex;flex-wrap:wrap;gap:0.45rem;align-items:center;padding:0.55rem 0.75rem;margin-bottom:0.55rem;border:1px solid var(--border-subtle);border-radius:var(--radius-sm);background:var(--surface-subtle);">
        <span class="field-label" style="margin:0;white-space:nowrap;">${icons.cloudSync} 交付到 Google 云端文件夹：</span>
        <input
          type="text"
          id="input-ho-drive-folder"
          class="text-input"
          style="flex:1;min-inline-size:240px;"
          placeholder="粘贴目标 Google Drive 云端文件夹链接 (https://drive.google.com/drive/folders/...)..."
          value="${esc(store.hoDriveFolderUrl)}"
        />
        <button type="button" id="btn-ho-drive-current" class="btn btn-compact" ${store.busy ? "disabled" : ""}>
          生成当前表到云端
        </button>
        <button type="button" id="btn-ho-drive-all" class="btn btn-primary btn-compact" ${store.busy ? "disabled" : ""}>
          全部生成到云端文件夹 (${batch.workbooks.length})
        </button>
      </div>

      <div style="display:flex;flex-wrap:wrap;gap:0.35rem;margin-bottom:0.55rem;max-block-size:92px;overflow-y:auto;">
        ${batch.workbooks
          .map((wb) => {
            const isAct = wb.key === activeWb.key;
            const warnCnt = wb.stats.warningCount + wb.stats.missingCount;
            const shortScript = (wb.e3ChineseTitle || wb.f3EnglishTitle || wb.sourceName).slice(0, 18);
            return `
              <button
                type="button"
                class="btn btn-compact ${isAct ? "btn-primary" : ""}"
                data-ho-wb-key="${esc(wb.key)}"
                title="${esc(wb.cloudTitle)}"
                style="font-size:0.76rem;"
              >
                <code>${esc(wb.langPrefix)}</code>
                <span>${esc(shortScript)}</span>
                <span style="opacity:0.85;">(${wb.stats.matchedCount}${warnCnt > 0 ? ` / ⚠${warnCnt}` : ""})</span>
                ${wb.deliveredCloudUrl ? `<span title="已生成到 Google 云端">☁✓</span>` : ""}
              </button>
            `;
          })
          .join("")}
      </div>

      <div class="inspector-toolbar" style="flex-wrap:wrap;gap:0.5rem;">
        <div style="display:flex;align-items:center;gap:0.5rem;flex-wrap:wrap;min-inline-size:0;">
          <code style="font-size:0.8rem;font-weight:600;color:var(--text-primary);background:var(--surface-subtle);padding:0.2rem 0.5rem;border-radius:var(--radius-sm);border:1px solid var(--border-subtle);">
            ${esc(activeWb.cloudTitle)}
          </code>
          <span class="field-hint">${esc(activeWb.h1Text || "")}</span>
          ${
            activeWb.deliveredCloudUrl
              ? `<a href="${esc(activeWb.deliveredCloudUrl)}" target="_blank" rel="noopener" class="btn btn-compact" style="font-size:0.74rem;color:var(--status-ok-fg);">打开已生成云端表格 ↗</a>`
              : ""
          }
        </div>
        <div style="display:flex;align-items:center;gap:0.45rem;margin-inline-start:auto;">
          <div class="segmented-group" role="group" aria-label="显示行范围">
            <button type="button" class="seg-option" data-ho-show-all="0" aria-pressed="${!store.hoShowAllRows}">
              仅看摘取与特殊代讲 (${activeWb.evaluatedRows.length})
            </button>
            <button type="button" class="seg-option" data-ho-show-all="1" aria-pressed="${store.hoShowAllRows}">
              全部 Script 行 (${totalScriptDataRows})
            </button>
          </div>
          <input
            type="search"
            id="input-ho-search"
            class="text-input"
            style="inline-size:190px;"
            placeholder="搜索中文 / 英文 / Note..."
            value="${esc(store.searchText)}"
          />
        </div>
      </div>

      <div class="table-wrapper">
        <table class="data-table">
          <thead>
            <tr>
              <th style="width:66px;">行 / Line</th>
              <th style="width:68px;">类型</th>
              <th style="width:62px;">状态</th>
              <th style="width:23%;">E列 中文（蓝字需摘）</th>
              <th style="width:24%;">F列 英文</th>
              <th style="width:30%;">H列 Note（保留英文提示+换行摘取 · 双击微调）</th>
              <th>匹配来源 / G列标记</th>
            </tr>
          </thead>
          <tbody>
            ${
              filteredRows.length === 0
                ? `<tr><td colspan="7" style="text-align:center;padding:2rem;" class="field-hint">${
                    activeWb.evaluatedRows.length === 0
                      ? "本篇未检测到需翻译的局部蓝字或特殊代讲模版行（可切换右上角「全部 Script 行」查看完整表格；导出时仍会完整合入模版并更新 H1 时长）。"
                      : "没有符合当前筛选条件的行。"
                  }</td></tr>`
                : filteredRows
                    .map((dr) => {
                      const cellCls =
                        dr.status === "matched"
                          ? "cell-matched"
                          : dr.status === "warning"
                            ? "cell-warning"
                            : dr.status === "missing"
                              ? "cell-missing"
                              : "";
                      const statusCls = `status-text-${dr.status}`;
                      return `
                        <tr data-ho-row="${dr.rowIndex}" style="${dr.isGreen ? "background:rgba(16,185,129,0.06);" : ""}">
                          <td style="font-variant-numeric:tabular-nums;font-size:0.76rem;">
                            <div>#${dr.excelRow}</div>
                            ${dr.lineNo ? `<div class="field-hint">L${esc(dr.lineNo.replace(/\.0$/, ""))}</div>` : ""}
                          </td>
                          <td><span class="field-hint">${esc(dr.typeLabel)}</span></td>
                          <td class="${cellCls}"><span class="${statusCls}">${esc(STATUS_LABEL[dr.status])}</span></td>
                          <td><div class="rich-cell-body">${renderScriptRichCellHtml(dr.eCell)}</div></td>
                          <td><div class="rich-cell-body">${renderScriptRichCellHtml(dr.fCell)}</div></td>
                          <td class="${cellCls}">
                            <div class="rich-target-wrap" data-ho-note-wrap="${dr.rowIndex}">
                              <div class="rich-cell-body rich-target-preview" data-ho-note-idx="${dr.rowIndex}" style="white-space:pre-wrap;" title="双击即可编辑 H 列 Note 内容">${renderTextWithPlaceholders(dr.noteText || "（空）")}</div>
                              <div class="rich-target-toolbar">
                                <button type="button" class="btn btn-compact btn-ho-edit-note" data-ho-note-idx="${dr.rowIndex}">微调</button>
                              </div>
                            </div>
                          </td>
                          <td style="font-size:0.78rem;line-height:1.45;">
                            <div>${esc(dr.sourceInfo)}</div>
                            ${dr.gText ? `<div class="field-hint">G列: ${esc(dr.gText)}</div>` : ""}
                          </td>
                        </tr>
                      `;
                    })
                    .join("")
            }
          </tbody>
        </table>
      </div>
    </section>
  `;

  // Bind events
  container.querySelectorAll<HTMLButtonElement>("[data-ho-wb-key]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const k = btn.dataset.hoWbKey;
      if (k) actions.onSelectWorkbook(k);
    });
  });

  container.querySelectorAll<HTMLButtonElement>("[data-ho-show-all]").forEach((btn) => {
    btn.addEventListener("click", () => {
      actions.onToggleShowAllRows(btn.dataset.hoShowAll === "1");
    });
  });

  container.querySelector<HTMLInputElement>("#input-ho-search")?.addEventListener("input", (e) => {
    actions.onChangeSearch((e.target as HTMLInputElement).value);
  });

  container.querySelector<HTMLInputElement>("#input-ho-drive-folder")?.addEventListener("input", (e) => {
    actions.onChangeDriveFolderUrl((e.target as HTMLInputElement).value.trim());
  });

  container.querySelector<HTMLButtonElement>("#btn-ho-dl-current")?.addEventListener("click", () => {
    actions.onDownloadSingleXlsx(activeWb);
  });

  container.querySelector<HTMLButtonElement>("#btn-ho-dl-zip")?.addEventListener("click", () => {
    actions.onDownloadAllZip(batch);
  });

  container.querySelector<HTMLButtonElement>("#btn-ho-drive-current")?.addEventListener("click", () => {
    const folderUrl =
      container.querySelector<HTMLInputElement>("#input-ho-drive-folder")?.value.trim() ??
      store.hoDriveFolderUrl;
    actions.onDeliverToDriveFolder([activeWb], folderUrl);
  });

  container.querySelector<HTMLButtonElement>("#btn-ho-drive-all")?.addEventListener("click", () => {
    const folderUrl =
      container.querySelector<HTMLInputElement>("#input-ho-drive-folder")?.value.trim() ??
      store.hoDriveFolderUrl;
    actions.onDeliverToDriveFolder(batch.workbooks, folderUrl);
  });

  const enterNoteEditMode = (rowIdx: number) => {
    const wrap = container.querySelector<HTMLElement>(`[data-ho-note-wrap="${rowIdx}"]`);
    if (!wrap || wrap.querySelector("textarea")) return;
    const currentNote =
      activeWb.updatedNotesByRowIndex.get(rowIdx) ??
      (activeWb.sourceScript.rows[rowIdx]?.[7]?.text ?? "");

    wrap.innerHTML = `
      <textarea class="text-area inline-target-editor-auto">${esc(currentNote)}</textarea>
      <div class="rich-target-toolbar">
        <button type="button" class="btn btn-compact btn-primary btn-ho-done-note">完成</button>
      </div>
    `;
    const ta = wrap.querySelector<HTMLTextAreaElement>("textarea")!;
    const fitHeight = () => {
      ta.style.height = "auto";
      ta.style.height = `${Math.max(64, ta.scrollHeight + 4)}px`;
    };
    fitHeight();
    ta.focus();
    ta.addEventListener("input", fitHeight);

    const commit = () => {
      const nextVal = ta.value;
      actions.onEditWorkbookNote(activeWb.key, rowIdx, nextVal);
      wrap.innerHTML = `
        <div class="rich-cell-body rich-target-preview" data-ho-note-idx="${rowIdx}" style="white-space:pre-wrap;" title="双击即可编辑 H 列 Note 内容">${renderTextWithPlaceholders(nextVal || "（空）")}</div>
        <div class="rich-target-toolbar">
          <button type="button" class="btn btn-compact btn-ho-edit-note" data-ho-note-idx="${rowIdx}">微调</button>
        </div>
      `;
      wireNoteWrap(wrap, rowIdx);
    };

    wrap.querySelector<HTMLButtonElement>(".btn-ho-done-note")?.addEventListener("click", commit);
    ta.addEventListener("blur", (ev) => {
      const rel = ev.relatedTarget as HTMLElement | null;
      if (rel && wrap.contains(rel)) return;
      commit();
    });
  };

  const wireNoteWrap = (wrap: HTMLElement, rowIdx: number) => {
    wrap.querySelector<HTMLElement>(".rich-target-preview")?.addEventListener("dblclick", () => {
      enterNoteEditMode(rowIdx);
    });
    wrap.querySelector<HTMLButtonElement>(".btn-ho-edit-note")?.addEventListener("click", () => {
      enterNoteEditMode(rowIdx);
    });
  };

  container.querySelectorAll<HTMLElement>("[data-ho-note-wrap]").forEach((wrap) => {
    const idx = Number.parseInt(wrap.dataset.hoNoteWrap || "-1", 10);
    if (idx >= 0) wireNoteWrap(wrap, idx);
  });
}
