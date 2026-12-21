import {
  buildKeywordsList,
  cloneDefaultPartMergeLanguages,
  COMMON_STANDARD_FONTS,
  DEFAULT_BODY_PT,
  DEFAULT_CITATION_PT,
  DEFAULT_LINE_PT,
  DEFAULT_TITLE_PT,
  detectLangCodeFromCol3Script,
  detectPartLangCodeFromHint,
  getPartMergeTriPrefix,
  getPrioritizedPartLangOptions,
  isAlreadyMergedTrilingualOrMonoOutput,
  naturalSortPartItems,
  type PartMergeLangEntry,
  recordRecentPartLang,
} from "../catalog/part-merge-langs";
import { packZipEntries } from "../docx/zip-codec";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import {
  createGeminiPartSpanAligner,
  groupPartDocsForMerge,
  inspectPartDocxQuick,
  type PartInputDoc,
  type PartMergeGeneratedFile,
  type PartOutputMode,
  type PartQuoteMode,
  previewExpectedOutputNames,
  runPartMergePipeline,
  splitWholeArticlesByReferenceParts,
} from "../workflows/part-merge";
import { icons } from "./icons";
import { savePrefsToStorage, store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function downloadBlobBytes(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1200);
}

function getParentLeafName(dirPath: string): string {
  const clean = (dirPath || "").replace(/[\\/]+$/, "");
  if (!clean) return "";
  const segs = clean.split(/[\\/]/);
  return segs[segs.length - 1] ?? "";
}

// Recursive WebKit FileSystemEntry reader for browser folder drag-and-drop fallback
interface DroppedBrowserFile {
  file: File;
  virtualParentDir: string;
}

async function readWebkitEntryRecursive(
  entry: FileSystemEntry,
  parentVirtualDir: string,
  out: DroppedBrowserFile[],
): Promise<void> {
  if (!entry || entry.name.startsWith("~$") || entry.name.startsWith(".")) return;
  if (entry.isFile) {
    const fileEntry = entry as FileSystemFileEntry;
    const file = await new Promise<File | null>((resolve) => {
      fileEntry.file(
        (f) => resolve(f),
        () => resolve(null),
      );
    });
    if (file && file.name.toLowerCase().endsWith(".docx") && !file.name.startsWith("~$")) {
      out.push({
        file,
        virtualParentDir: parentVirtualDir || "拖拽载入",
      });
    }
    return;
  }
  if (entry.isDirectory) {
    const dirEntry = entry as FileSystemDirectoryEntry;
    const nextDir = parentVirtualDir ? `${parentVirtualDir}/${entry.name}` : entry.name;
    const reader = dirEntry.createReader();
    const allEntries: FileSystemEntry[] = [];
    while (true) {
      const batch = await new Promise<FileSystemEntry[]>((resolve) => {
        reader.readEntries(
          (entries) => resolve(entries || []),
          () => resolve([]),
        );
      });
      if (batch.length === 0) break;
      allEntries.push(...batch);
    }
    allEntries.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    for (const child of allEntries) {
      await readWebkitEntryRecursive(child, nextDir, out);
    }
  }
}

async function extractDroppedItems(
  dt: DataTransfer,
): Promise<{ localPaths: string[]; browserFiles: DroppedBrowserFile[]; hadDirectory: boolean }> {
  const localPaths: string[] = [];
  const seenPaths = new Set<string>();
  let hadDirectory = false;

  // Snapshot synchronous DataTransfer items & files before any await!
  const rawFiles = Array.from(dt.files || []);
  const webkitEntries: FileSystemEntry[] = [];
  if (dt.items) {
    for (let i = 0; i < dt.items.length; i += 1) {
      const item = dt.items[i];
      if (item.kind !== "file") continue;
      const entry = (
        item as DataTransferItem & { webkitGetAsEntry?: () => FileSystemEntry | null }
      ).webkitGetAsEntry?.();
      if (entry) {
        if (entry.isDirectory) hadDirectory = true;
        webkitEntries.push(entry);
      }
    }
  }

  for (const f of rawFiles) {
    const p = hostBridge.getDroppedFilePath(f);
    if (p && !seenPaths.has(p.toLowerCase())) {
      seenPaths.add(p.toLowerCase());
      localPaths.push(p);
    }
  }

  // If Electron preload resolved real OS paths for all dropped items, use disk scanning directly
  if (localPaths.length > 0 && localPaths.length >= Math.max(1, webkitEntries.length)) {
    return { localPaths, browserFiles: [], hadDirectory };
  }

  const browserFiles: DroppedBrowserFile[] = [];
  if (webkitEntries.length > 0) {
    for (const entry of webkitEntries) {
      await readWebkitEntryRecursive(entry, "", browserFiles);
    }
  } else {
    for (const f of rawFiles) {
      if (f.name.toLowerCase().endsWith(".docx") && !f.name.startsWith("~$")) {
        browserFiles.push({ file: f, virtualParentDir: "拖拽载入" });
      }
    }
  }
  return { localPaths: [], browserFiles, hadDirectory };
}

let docSeqCounter = 1;
function nextDocId(): string {
  return `pm_doc_${Date.now()}_${docSeqCounter++}`;
}

interface MountedPartMergeController {
  container: HTMLElement;
  syncFromStore: () => void;
}

let mountedCtrl: MountedPartMergeController | null = null;

export function renderPartMergeWorkspace(
  container: HTMLElement,
  langDialog: HTMLDialogElement,
): void {
  if (mountedCtrl && mountedCtrl.container === container && container.childElementCount > 0) {
    mountedCtrl.syncFromStore();
    return;
  }

  const selectedMergeIds = new Set<string>();
  let lastClickedMergeIdx = -1;
  let draggingDocId = "";

  const selectedSplitIds = new Set<string>();
  let lastClickedSplitIdx = -1;
  let logBoxHeightPx = 185;

  container.innerHTML = `
    <div class="pm-workspace">
      <div class="pm-subtabs-bar" role="tablist" aria-label="分part稿合并与拆分模式切换">
        <button
          type="button"
          role="tab"
          id="pm-tab-merge"
          class="tab-btn pm-subtab-btn"
          aria-controls="pm-panel-merge"
          aria-selected="${store.pmSubTab === "merge"}"
          tabindex="${store.pmSubTab === "merge" ? "0" : "-1"}"
        >
          6A. 分part稿整理 / 多文件夹批量合并
        </button>
        <button
          type="button"
          role="tab"
          id="pm-tab-split"
          class="tab-btn pm-subtab-btn"
          aria-controls="pm-panel-split"
          aria-selected="${store.pmSubTab === "split"}"
          tabindex="${store.pmSubTab === "split" ? "0" : "-1"}"
        >
          6B. 整篇按旧参考稿拆分为分part（批量拆part）
        </button>
      </div>

      <div class="pm-upper-pane" id="pm-upper-pane">
        <!-- Sub-Tab 6A: 分part稿整理 / 多文件夹批量合并 -->
        <section
          role="tabpanel"
          id="pm-panel-merge"
          aria-labelledby="pm-tab-merge"
          ${store.pmSubTab === "merge" ? "" : 'hidden="until-found"'}
        >
          <div class="pm-tabpanel-inner">
            <fieldset class="pm-section-card" id="pm-merge-cfg-fieldset">
              <legend class="pm-section-legend">
                1. 分part稿整理/合并设置（支持多子文件夹批量分别合并 · 蓝/红/加粗精准同步 · 可选输出外文单语稿）
              </legend>

              <div
                id="pm-merge-dropzone"
                class="pm-dropzone"
                tabindex="0"
                role="button"
                aria-label="拖入分篇文件夹或多个 Part .docx 文档，或按回车选择 Word 文档"
              >
                <span class="pm-dropzone-text">
                  直接拖入分篇文件夹（或含多个篇目子文件夹的总目录）、多个 Part .docx（自动按篇目分组排序合并）
                </span>
              </div>

              <div class="pm-toolbar-row">
                <button type="button" class="btn btn-compact" id="pm-btn-add-folder">选择文件夹批量载入...</button>
                <button type="button" class="btn btn-compact" id="pm-btn-add-files">选择 Word 文档...</button>
                <button type="button" class="btn btn-compact" id="pm-btn-move-up">⬆ 上移</button>
                <button type="button" class="btn btn-compact" id="pm-btn-move-down">⬇ 下移</button>
                <button type="button" class="btn btn-compact" id="pm-btn-auto-sort">🔄 按Part自动排序</button>
                <button type="button" class="btn btn-compact" id="pm-btn-remove-sel">移除选中</button>
                <button type="button" class="btn btn-compact" id="pm-btn-clear-all">清空列表</button>
              </div>

              <div class="pm-dir-row">
                <label class="pm-inline-label" for="pm-input-outdir">输出保存目录：</label>
                <input
                  type="text"
                  id="pm-input-outdir"
                  class="text-input pm-input-compact"
                  placeholder="载入本地文档后自动填入所在文件夹，也可手动指定或点右侧浏览..."
                />
                <button type="button" class="btn btn-compact" id="pm-btn-browse-outdir">浏览...</button>
                <button type="button" class="btn btn-compact" id="pm-btn-open-outdir">打开目录</button>
              </div>

              <div class="pm-meta-row">
                <div class="pm-meta-group">
                  <label class="pm-inline-label" for="pm-select-lang">目标语种：</label>
                  <select id="pm-select-lang" class="select-input pm-input-compact pm-lang-select"></select>
                  <label class="checkbox-row pm-chk-compact" for="pm-chk-lock-lang">
                    <input type="checkbox" id="pm-chk-lock-lang" />
                    <span>固定语种</span>
                  </label>
                  <button type="button" class="btn btn-compact" id="pm-btn-manage-langs">管理语种/字体...</button>
                </div>

                <div class="pm-meta-group">
                  <label class="pm-inline-label" for="pm-input-triprefix">三语前缀：</label>
                  <input
                    type="text"
                    id="pm-input-triprefix"
                    class="text-input pm-input-compact pm-prefix-input"
                    placeholder="中英外"
                  />
                </div>

                <div class="pm-meta-group">
                  <label class="pm-inline-label" for="pm-input-date">日期：</label>
                  <input
                    type="text"
                    id="pm-input-date"
                    class="text-input pm-input-compact mono-input pm-date-input"
                    maxlength="8"
                  />
                </div>

                <div class="pm-meta-group pm-quote-group">
                  <label class="pm-inline-label" for="pm-select-quote">引号规则：</label>
                  <select id="pm-select-quote" class="select-input pm-input-compact">
                    <option value="auto">自动规范化为弯引号 “” ‘’（法语保留 « »）</option>
                    <option value="curly">全部强制转换为弯引号 “” ‘’</option>
                    <option value="skip">保持原稿直/弯引号不变</option>
                  </select>
                </div>
              </div>

              <div class="pm-radios-row" role="radiogroup" aria-label="输出方式">
                <span class="pm-inline-label pm-bold-label">输出方式：</span>
                <label class="pm-radio-item" for="pm-mode-single">
                  <input type="radio" name="pm-output-mode" id="pm-mode-single" value="single_only" />
                  <span>仅输出各单篇（默认，单文档含多part自动合并）</span>
                </label>
                <label class="pm-radio-item" for="pm-mode-merged">
                  <input type="radio" name="pm-output-mode" id="pm-mode-merged" value="merged_only" />
                  <span>仅输出汇总合并总文档（按顺序合并为 1 份，去掉序号）</span>
                </label>
                <label class="pm-radio-item" for="pm-mode-both">
                  <input type="radio" name="pm-output-mode" id="pm-mode-both" value="both" />
                  <span>各单篇 + 汇总合并总文档同时输出</span>
                </label>
              </div>

              <div class="pm-checks-grid">
                <label class="checkbox-row pm-chk-compact" for="pm-chk-mono">
                  <input type="checkbox" id="pm-chk-mono" />
                  <span>同时输出外文单语稿（仅保留第 3 列目标语言纯文本排版，供交通使用）</span>
                </label>
                <label class="checkbox-row pm-chk-compact" for="pm-chk-del-cmts">
                  <input type="checkbox" id="pm-chk-del-cmts" />
                  <span>删除全部批注（不勾选则自动删一致批注，保留不一致/提示批注）</span>
                </label>
                <label class="checkbox-row pm-chk-compact" for="pm-chk-ai">
                  <input type="checkbox" id="pm-chk-ai" />
                  <span>使用 AI 自动同步第 3 列段内局部引文蓝字/加粗（严格镜像第 2 列，不误加粗普通叙述）</span>
                </label>
                <label class="checkbox-row pm-chk-compact" for="pm-chk-red">
                  <input type="checkbox" id="pm-chk-red" />
                  <span>同步标记红色字体到第 3 列</span>
                </label>
              </div>
            </fieldset>

            <section class="pm-section-card pm-queue-card" aria-labelledby="pm-queue-legend">
              <h2 class="pm-section-legend" id="pm-queue-legend">
                2. 分篇顺序与输出定稿命名预览（支持 Part 0~10+ 自动排序 · 鼠标按住行上下拖动或点上移/下移可手动调序）
              </h2>

              <div class="pm-table-scroll">
                <table class="pm-queue-table">
                  <caption class="sr-only">分篇顺序与预计输出定稿文件名列表</caption>
                  <thead>
                    <tr>
                      <th scope="col" class="pm-col-seq">排序</th>
                      <th scope="col" class="pm-col-name">原文档名</th>
                      <th scope="col" class="pm-col-part">分篇号</th>
                      <th scope="col" class="pm-col-rows">表格行数</th>
                      <th scope="col" class="pm-col-preview">预计输出文件名</th>
                    </tr>
                  </thead>
                  <tbody id="pm-merge-tbody"></tbody>
                </table>
              </div>

              <div class="pm-run-bar">
                <div class="pm-summary-text" id="pm-merge-summary"></div>
                <button type="button" class="btn btn-primary pm-cta-btn" id="pm-btn-run-merge">
                  开始分part稿整理 / 合并
                </button>
              </div>
            </section>
          </div>
        </section>

        <!-- Sub-Tab 6B: 整篇按旧参考稿拆分为分part（批量拆part） -->
        <section
          role="tabpanel"
          id="pm-panel-split"
          aria-labelledby="pm-tab-split"
          ${store.pmSubTab === "split" ? "" : 'hidden="until-found"'}
        >
          <div class="pm-tabpanel-inner">
            <fieldset class="pm-section-card" id="pm-split-cfg-fieldset">
              <legend class="pm-section-legend">
                1. 批量拆part设置（输入多篇完整文档 + 旧分part参考文件夹 → 按原边界自动拆成对应分part子文件夹）
              </legend>

              <div
                id="pm-split-dropzone"
                class="pm-dropzone"
                tabindex="0"
                role="button"
                aria-label="拖入待拆分整篇 .docx 或整篇文件夹，或按回车选择整篇文档"
              >
                <span class="pm-dropzone-text">
                  直接将「待拆分整篇 .docx / 整篇文件夹」拖入此处载入（支持多篇批量同时拆分）
                </span>
              </div>

              <div class="pm-toolbar-row">
                <button type="button" class="btn btn-compact" id="pm-split-btn-add-files">添加整篇文档...</button>
                <button type="button" class="btn btn-compact" id="pm-split-btn-add-folder">添加整篇文件夹...</button>
                <button type="button" class="btn btn-compact" id="pm-split-btn-remove-sel">移除选中</button>
                <button type="button" class="btn btn-compact" id="pm-split-btn-clear-all">清空列表</button>
              </div>

              <div class="pm-dir-row">
                <label class="pm-inline-label" for="pm-split-input-refdir">旧分part参考目录：</label>
                <input
                  type="text"
                  id="pm-split-input-refdir"
                  class="text-input pm-input-compact"
                  placeholder="选择或拖入旧分part参考文件夹（支持含多篇子目录）..."
                />
                <button type="button" class="btn btn-compact" id="pm-split-btn-browse-ref">浏览...</button>
              </div>

              <div class="pm-dir-row">
                <label class="pm-inline-label" for="pm-split-input-outdir">拆part输出目录：</label>
                <input
                  type="text"
                  id="pm-split-input-outdir"
                  class="text-input pm-input-compact"
                  placeholder="每篇整稿将在该目录下自动生成各自独立子文件夹（内含 01..N 各 part）..."
                />
                <button type="button" class="btn btn-compact" id="pm-split-btn-browse-out">浏览...</button>
                <button type="button" class="btn btn-compact" id="pm-split-btn-open-out">打开目录</button>
              </div>

              <div class="pm-meta-row">
                <div class="pm-meta-group">
                  <label class="pm-inline-label" for="pm-split-input-date">输出日期 (YYYYMMDD)：</label>
                  <input
                    type="text"
                    id="pm-split-input-date"
                    class="text-input pm-input-compact mono-input pm-date-input"
                    maxlength="8"
                  />
                </div>
                <span class="field-hint">
                  说明：每篇整稿按内容指纹与标题自动匹配对应参考分part组，单调对齐起止边界，100%保留全部行与对应批注。
                </span>
              </div>
            </fieldset>

            <section class="pm-section-card pm-queue-card" aria-labelledby="pm-split-queue-legend">
              <h2 class="pm-section-legend" id="pm-split-queue-legend">2. 待拆分整篇队列</h2>

              <div class="pm-table-scroll">
                <table class="pm-queue-table">
                  <caption class="sr-only">待拆分整篇 Word 文档队列</caption>
                  <thead>
                    <tr>
                      <th scope="col" class="pm-col-seq">序号</th>
                      <th scope="col" class="pm-col-name">待拆分整篇文档名</th>
                      <th scope="col" class="pm-col-preview">所在目录</th>
                    </tr>
                  </thead>
                  <tbody id="pm-split-tbody"></tbody>
                </table>
              </div>

              <div class="pm-run-bar">
                <div class="pm-summary-text" id="pm-split-summary"></div>
                <button type="button" class="btn btn-primary pm-cta-btn" id="pm-btn-run-split">
                  开始按参考稿批量拆分为分part稿
                </button>
              </div>
            </section>
          </div>
        </section>
      </div>

      <!-- Resizable Horizontal Splitter -->
      <div
        class="pm-splitter"
        id="pm-splitter"
        role="separator"
        aria-orientation="horizontal"
        aria-label="上下拖动调节实时日志区高度"
        tabindex="0"
      >
        <span class="pm-splitter-grip" aria-hidden="true"></span>
      </div>

      <!-- Section 3: Shared Live Progress & Execution Log -->
      <section class="pm-section-card pm-log-card" id="pm-log-card" aria-labelledby="pm-log-legend">
        <h2 class="pm-section-legend" id="pm-log-legend">
          3. 实时进度与执行日志（可拖动上方分隔条调节高度）
        </h2>

        <div class="pm-progress-header">
          <div class="pm-stage-label" id="pm-stage-label" role="status" aria-live="polite"></div>
          <div class="pm-pct-label mono-input" id="pm-pct-label">0%</div>
        </div>

        <div
          class="pm-progress-track"
          id="pm-progressbar"
          role="progressbar"
          aria-label="分part整理合并执行进度"
          aria-valuemin="0"
          aria-valuemax="100"
          aria-valuenow="0"
        >
          <div class="pm-progress-fill" id="pm-progress-fill" style="inline-size: 0%"></div>
        </div>

        <div class="pm-log-toolbar">
          <span class="pm-log-caption">合并排版、样式同步与导出日志：</span>
          <button type="button" class="btn btn-compact" id="pm-btn-clear-log">清空日志</button>
        </div>

        <pre class="pm-log-box" id="pm-log-box" style="block-size: ${logBoxHeightPx}px"></pre>
      </section>
    </div>
  `;

  // Query DOM elements
  const tabMerge = container.querySelector<HTMLButtonElement>("#pm-tab-merge")!;
  const tabSplit = container.querySelector<HTMLButtonElement>("#pm-tab-split")!;
  const panelMerge = container.querySelector<HTMLElement>("#pm-panel-merge")!;
  const panelSplit = container.querySelector<HTMLElement>("#pm-panel-split")!;

  const mergeFieldset = container.querySelector<HTMLFieldSetElement>("#pm-merge-cfg-fieldset")!;
  const splitFieldset = container.querySelector<HTMLFieldSetElement>("#pm-split-cfg-fieldset")!;
  const mergeDropzone = container.querySelector<HTMLElement>("#pm-merge-dropzone")!;
  const splitDropzone = container.querySelector<HTMLElement>("#pm-split-dropzone")!;

  const inputOutDir = container.querySelector<HTMLInputElement>("#pm-input-outdir")!;
  const selectLang = container.querySelector<HTMLSelectElement>("#pm-select-lang")!;
  const chkLockLang = container.querySelector<HTMLInputElement>("#pm-chk-lock-lang")!;
  const inputTriPrefix = container.querySelector<HTMLInputElement>("#pm-input-triprefix")!;
  const inputDate = container.querySelector<HTMLInputElement>("#pm-input-date")!;
  const selectQuote = container.querySelector<HTMLSelectElement>("#pm-select-quote")!;
  const chkMono = container.querySelector<HTMLInputElement>("#pm-chk-mono")!;
  const chkDelCmts = container.querySelector<HTMLInputElement>("#pm-chk-del-cmts")!;
  const chkAi = container.querySelector<HTMLInputElement>("#pm-chk-ai")!;
  const chkRed = container.querySelector<HTMLInputElement>("#pm-chk-red")!;

  const mergeTbody = container.querySelector<HTMLTableSectionElement>("#pm-merge-tbody")!;
  const mergeSummary = container.querySelector<HTMLElement>("#pm-merge-summary")!;
  const btnRunMerge = container.querySelector<HTMLButtonElement>("#pm-btn-run-merge")!;

  const inputSplitRefDir = container.querySelector<HTMLInputElement>("#pm-split-input-refdir")!;
  const inputSplitOutDir = container.querySelector<HTMLInputElement>("#pm-split-input-outdir")!;
  const inputSplitDate = container.querySelector<HTMLInputElement>("#pm-split-input-date")!;
  const splitTbody = container.querySelector<HTMLTableSectionElement>("#pm-split-tbody")!;
  const splitSummary = container.querySelector<HTMLElement>("#pm-split-summary")!;
  const btnRunSplit = container.querySelector<HTMLButtonElement>("#pm-btn-run-split")!;

  const stageLabel = container.querySelector<HTMLElement>("#pm-stage-label")!;
  const pctLabel = container.querySelector<HTMLElement>("#pm-pct-label")!;
  const progressBar = container.querySelector<HTMLElement>("#pm-progressbar")!;
  const progressFill = container.querySelector<HTMLElement>("#pm-progress-fill")!;
  const logBox = container.querySelector<HTMLPreElement>("#pm-log-box")!;
  const splitter = container.querySelector<HTMLElement>("#pm-splitter")!;

  const appendLog = (line: string) => {
    store.pmLogs.push(line);
    if (store.pmLogs.length > 1500) {
      store.pmLogs.splice(0, store.pmLogs.length - 1500);
    }
    logBox.textContent = store.pmLogs.join("\n");
    logBox.scrollTop = logBox.scrollHeight;
  };

  const setStageProgress = (pct: number, text: string) => {
    const clamped = Math.max(0, Math.min(100, Math.round(pct)));
    store.pmProgressPct = clamped;
    store.pmStageText = text;
    stageLabel.textContent = text;
    pctLabel.textContent = `${clamped}%`;
    progressBar.setAttribute("aria-valuenow", String(clamped));
    progressFill.style.inlineSize = `${clamped}%`;
  };

  const switchSubTab = (sub: "merge" | "split", focusTab = false) => {
    store.pmSubTab = sub;
    savePrefsToStorage();

    const isMerge = sub === "merge";
    tabMerge.setAttribute("aria-selected", String(isMerge));
    tabMerge.tabIndex = isMerge ? 0 : -1;
    tabSplit.setAttribute("aria-selected", String(!isMerge));
    tabSplit.tabIndex = !isMerge ? 0 : -1;

    if (isMerge) {
      panelMerge.removeAttribute("hidden");
      panelSplit.setAttribute("hidden", "until-found");
      if (focusTab) tabMerge.focus();
    } else {
      panelSplit.removeAttribute("hidden");
      panelMerge.setAttribute("hidden", "until-found");
      if (focusTab) tabSplit.focus();
    }
  };

  // Sub-tab click, keyboard roving tabindex, and Ctrl+F beforematch support
  tabMerge.addEventListener("click", () => switchSubTab("merge"));
  tabSplit.addEventListener("click", () => switchSubTab("split"));
  for (const tBtn of [tabMerge, tabSplit]) {
    tBtn.addEventListener("keydown", (ev) => {
      if (ev.key === "ArrowRight" || ev.key === "ArrowLeft") {
        ev.preventDefault();
        switchSubTab(store.pmSubTab === "merge" ? "split" : "merge", true);
      } else if (ev.key === "Home") {
        ev.preventDefault();
        switchSubTab("merge", true);
      } else if (ev.key === "End") {
        ev.preventDefault();
        switchSubTab("split", true);
      }
    });
  }
  panelMerge.addEventListener("beforematch", () => switchSubTab("merge"));
  panelSplit.addEventListener("beforematch", () => switchSubTab("split"));

  // Resizable splitter between queue table and execution log
  splitter.addEventListener("pointerdown", (ev) => {
    ev.preventDefault();
    const startY = ev.clientY;
    const startH = logBox.getBoundingClientRect().height;
    splitter.setPointerCapture(ev.pointerId);

    const onMove = (me: PointerEvent) => {
      const delta = startY - me.clientY;
      logBoxHeightPx = Math.max(96, Math.min(460, Math.round(startH + delta)));
      logBox.style.blockSize = `${logBoxHeightPx}px`;
    };
    const onUp = (ue: PointerEvent) => {
      splitter.releasePointerCapture(ue.pointerId);
      splitter.removeEventListener("pointermove", onMove);
      splitter.removeEventListener("pointerup", onUp);
    };
    splitter.addEventListener("pointermove", onMove);
    splitter.addEventListener("pointerup", onUp);
  });

  const refreshLangSelectOptions = () => {
    const opts = getPrioritizedPartLangOptions(store.pmLanguages, store.pmRecentLangs);
    const curVal = (store.pmLangCode || "AUTO").toUpperCase();
    selectLang.innerHTML = opts
      .map(
        (o) =>
          `<option value="${esc(o.value)}" ${o.value === curVal ? "selected" : ""}>${esc(o.label)}</option>`,
      )
      .join("");
    if (selectLang.value !== curVal && opts.some((o) => o.value === curVal)) {
      selectLang.value = curVal;
    }

    // Update triPrefix placeholder dynamically from current/detected language
    let effCode = curVal;
    if (effCode === "AUTO" && store.pmFiles.length > 0) {
      const first = store.pmFiles[0];
      effCode =
        detectPartLangCodeFromHint(
          `${getParentLeafName(first.parentDir)} ${first.fileName}`,
          store.pmLanguages,
        ) ||
        detectLangCodeFromCol3Script(first.cachedMeta?.col3Sample || "") ||
        "AUTO";
    }
    inputTriPrefix.placeholder = getPartMergeTriPrefix(effCode, store.pmLanguages);
  };

  const renderMergeQueueTable = () => {
    const docsMeta = store.pmFiles.map((d) => ({
      id: d.id,
      fileName: d.fileName,
      parentDir: d.parentDir,
      baseTitle: d.cachedMeta?.baseTitle || d.fileName.replace(/\.docx$/i, ""),
      partNum: d.cachedMeta?.partNum ?? null,
    }));

    const expectedMap = previewExpectedOutputNames({
      docs: docsMeta,
      outputMode: store.pmOutputMode,
      preserveInputOrder: store.pmManualOrder,
      forceMergeByFolder: store.pmForceMergeByFolder,
      langCode: store.pmLangCode,
      triPrefixOverride: store.pmTriPrefix,
      dateYmd: store.pmDateYmd,
      languages: store.pmLanguages,
    });

    const distinctParents = new Set(
      store.pmFiles.map((d) => (d.parentDir || "").replace(/[\\/]+$/, "").toLowerCase()),
    );
    const showFolderChip = distinctParents.size > 1;

    if (store.pmFiles.length === 0) {
      mergeTbody.innerHTML = `
        <tr class="pm-empty-row">
          <td colspan="5">暂无待整理文档 — 请将分篇文件夹或 Part .docx 拖入上方虚线框，或点击「选择文件夹批量载入...」</td>
        </tr>
      `;
    } else {
      mergeTbody.innerHTML = store.pmFiles
        .map((doc, idx) => {
          const isSel = selectedMergeIds.has(doc.id);
          const meta = doc.cachedMeta;
          const partTag =
            meta?.partNum !== null && meta?.partNum !== undefined
              ? `Part ${String(meta.partNum).padStart(2, "0")}`
              : meta && meta.tableCount > 1
                ? `多表(${meta.tableCount})`
                : "—";
          const rowsTag = meta ? `${meta.rowCount}` : "...";
          const previewName = expectedMap.get(doc.id) || "";
          const folderChip = showFolderChip
            ? `<span class="pm-folder-badge">${esc(getParentLeafName(doc.parentDir))}</span> `
            : "";

          return `
            <tr
              class="pm-data-row ${isSel ? "pm-row-selected" : ""}"
              data-doc-id="${esc(doc.id)}"
              data-row-idx="${idx}"
              draggable="true"
              aria-selected="${isSel}"
              title="按住上下拖动可手动调整合并顺序；双击打开所在文件夹"
            >
              <td class="pm-col-seq mono-cell">${idx + 1}</td>
              <td class="pm-col-name">${folderChip}${esc(doc.fileName)}</td>
              <td class="pm-col-part mono-cell">${esc(partTag)}</td>
              <td class="pm-col-rows mono-cell">${esc(rowsTag)}</td>
              <td class="pm-col-preview pm-preview-cell">${esc(previewName)}</td>
            </tr>
          `;
        })
        .join("");
    }

    // Summary line
    if (store.pmFiles.length === 0) {
      mergeSummary.textContent =
        "当前共 0 份文档 ｜ 支持多篇 Part 1..N 排序合并，或单文档内多 Part 表格一键合并";
    } else {
      const groups = groupPartDocsForMerge(docsMeta, {
        preserveInputOrder: store.pmManualOrder,
        forceMergeByFolder: store.pmForceMergeByFolder,
      });
      const totalRows = store.pmFiles.reduce(
        (acc, f) => acc + (f.cachedMeta?.rowCount ?? 0),
        0,
      );
      const orderTag = store.pmManualOrder ? "手动顺序（已锁定）" : "按 Part 自动自然排序";
      mergeSummary.textContent = `当前共 ${store.pmFiles.length} 份文档（识别为 ${groups.length} 个篇目组 · 共 ${totalRows} 行 · ${orderTag}）`;
    }
  };

  const renderSplitQueueTable = () => {
    if (store.pmSplitWholeFiles.length === 0) {
      splitTbody.innerHTML = `
        <tr class="pm-empty-row">
          <td colspan="3">暂无待拆分整篇文档 — 请拖入整篇 .docx 或点击上方「添加整篇文档...」</td>
        </tr>
      `;
    } else {
      splitTbody.innerHTML = store.pmSplitWholeFiles
        .map((doc, idx) => {
          const isSel = selectedSplitIds.has(doc.id);
          return `
            <tr
              class="pm-data-row ${isSel ? "pm-row-selected" : ""}"
              data-split-id="${esc(doc.id)}"
              data-row-idx="${idx}"
              aria-selected="${isSel}"
            >
              <td class="pm-col-seq mono-cell">${idx + 1}</td>
              <td class="pm-col-name">${esc(doc.fileName)}</td>
              <td class="pm-col-preview">${esc(doc.parentDir)}</td>
            </tr>
          `;
        })
        .join("");
    }

    const refNote =
      store.pmSplitRefFiles.length > 0
        ? ` ｜ 已载入内存参考分part ${store.pmSplitRefFiles.length} 份`
        : store.pmSplitRefDir
          ? ` ｜ 参考目录：${getParentLeafName(store.pmSplitRefDir) || store.pmSplitRefDir}`
          : "";
    splitSummary.textContent = `当前待拆分整篇：${store.pmSplitWholeFiles.length} 篇${refNote}`;
  };

  const syncFromStore = () => {
    switchSubTab(store.pmSubTab, false);
    refreshLangSelectOptions();

    if (document.activeElement !== inputOutDir) inputOutDir.value = store.pmOutputDir;
    chkLockLang.checked = store.pmLockLang;
    if (document.activeElement !== inputTriPrefix) inputTriPrefix.value = store.pmTriPrefix;
    if (document.activeElement !== inputDate) inputDate.value = store.pmDateYmd;
    selectQuote.value = store.pmQuoteMode;

    container
      .querySelectorAll<HTMLInputElement>('input[name="pm-output-mode"]')
      .forEach((r) => {
        r.checked = r.value === store.pmOutputMode;
      });

    chkMono.checked = store.pmExportMonolingual;
    chkDelCmts.checked = store.pmDeleteComments;
    chkAi.checked = store.pmEnableAi;
    chkRed.checked = store.pmSyncRed;

    if (document.activeElement !== inputSplitRefDir) {
      inputSplitRefDir.value = store.pmSplitRefDir;
    }
    if (document.activeElement !== inputSplitOutDir) {
      inputSplitOutDir.value = store.pmSplitOutDir;
    }
    if (document.activeElement !== inputSplitDate) {
      inputSplitDate.value = store.pmSplitDateYmd;
    }

    mergeFieldset.disabled = store.pmRunning;
    splitFieldset.disabled = store.pmRunning;
    btnRunMerge.disabled = store.pmRunning;
    btnRunSplit.disabled = store.pmRunning;

    stageLabel.textContent = store.pmStageText;
    pctLabel.textContent = `${store.pmProgressPct}%`;
    progressBar.setAttribute("aria-valuenow", String(store.pmProgressPct));
    progressFill.style.inlineSize = `${store.pmProgressPct}%`;
    logBox.textContent = store.pmLogs.join("\n");

    renderMergeQueueTable();
    renderSplitQueueTable();
  };

  // ---------------- Ingesting Files into 6A Queue ----------------

  const autoDetectLanguageOnLoad = () => {
    if (store.pmLockLang || store.pmFiles.length === 0) return;
    if (store.pmLangCode !== "AUTO") return;

    const first = store.pmFiles[0];
    const hintBlob = [
      getParentLeafName(first.parentDir),
      ...store.pmFiles.slice(0, 3).map((d) => d.fileName),
    ].join(" ");
    const det =
      detectPartLangCodeFromHint(hintBlob, store.pmLanguages) ||
      detectLangCodeFromCol3Script(first.cachedMeta?.col3Sample || "");
    if (det) {
      refreshLangSelectOptions();
      appendLog(
        `🌐 自动识别目标语种：${det}（三语前缀：${getPartMergeTriPrefix(det, store.pmLanguages)}）`,
      );
    } else {
      refreshLangSelectOptions();
    }
  };

  const addDocsToMergeQueue = async (
    incoming: PartInputDoc[],
    suggestedOutDir = "",
  ) => {
    if (incoming.length === 0) {
      appendLog("⚠️ 未在所选路径中找到可载入的 .docx 分篇文档。");
      return;
    }

    // Deduplicate against existing queue by filePath or parentDir+fileName
    const existingKeys = new Set(
      store.pmFiles.map((d) =>
        (d.filePath || `${d.parentDir}::${d.fileName}`).toLowerCase(),
      ),
    );
    const added: PartInputDoc[] = [];
    for (const item of incoming) {
      const k = (item.filePath || `${item.parentDir}::${item.fileName}`).toLowerCase();
      if (existingKeys.has(k)) continue;
      existingKeys.add(k);
      added.push(item);
    }

    if (added.length === 0) {
      appendLog("ℹ️ 所选文档已全部在当前列表中，无需重复添加。");
      return;
    }

    if (suggestedOutDir && !store.pmOutputDir.trim()) {
      store.pmOutputDir = suggestedOutDir;
      inputOutDir.value = suggestedOutDir;
      savePrefsToStorage();
    }

    setStageProgress(10, `正在快速解析 ${added.length} 份文档标题与表格行数...`);
    for (let i = 0; i < added.length; i += 1) {
      const doc = added[i];
      try {
        const bytes = await doc.getBytes();
        doc.cachedMeta = await inspectPartDocxQuick(bytes, doc.fileName);
      } catch (err) {
        appendLog(
          `⚠️ 预解析《${doc.fileName}》失败：${err instanceof Error ? err.message : String(err)}`,
        );
      }
    }

    const combined = [...store.pmFiles, ...added];
    store.pmFiles = store.pmManualOrder
      ? combined
      : naturalSortPartItems(combined, (d) => d.fileName);

    autoDetectLanguageOnLoad();
    setStageProgress(0, `状态: 就绪（已载入 ${store.pmFiles.length} 份待整理文档）`);
    appendLog(`📂 已载入 ${added.length} 份文档（当前队列共 ${store.pmFiles.length} 份）。`);
    renderMergeQueueTable();
  };

  const ingestLocalPathsForMerge = async (
    paths: string[],
    excludeMergedOutputs: boolean,
  ) => {
    const scanned = await hostBridge.scanLocalDocxPaths(paths, excludeMergedOutputs);
    const docs: PartInputDoc[] = scanned.files.map((f) => ({
      id: nextDocId(),
      fileName: f.fileName,
      parentDir: f.parentDir,
      filePath: f.filePath,
      getBytes: () => hostBridge.readLocalDocxBytes(f.filePath),
    }));
    await addDocsToMergeQueue(docs, scanned.firstDir);
  };

  // ---------------- Ingesting Files into 6B Split Queue ----------------

  const addDocsToSplitQueue = (incoming: PartInputDoc[], suggestedBaseDir = "") => {
    if (incoming.length === 0) {
      appendLog("⚠️ 未找到待拆分的整篇 .docx 文档。");
      return;
    }
    const existing = new Set(
      store.pmSplitWholeFiles.map((d) =>
        (d.filePath || `${d.parentDir}::${d.fileName}`).toLowerCase(),
      ),
    );
    let addedCnt = 0;
    for (const item of incoming) {
      const k = (item.filePath || `${item.parentDir}::${item.fileName}`).toLowerCase();
      if (existing.has(k)) continue;
      existing.add(k);
      store.pmSplitWholeFiles.push(item);
      addedCnt += 1;
    }
    if (suggestedBaseDir && !store.pmSplitOutDir.trim()) {
      const sep = suggestedBaseDir.includes("\\") ? "\\" : "/";
      const defaultOut = `${suggestedBaseDir.replace(/[\\/]+$/, "")}${sep}拆part输出`;
      store.pmSplitOutDir = defaultOut;
      inputSplitOutDir.value = defaultOut;
      savePrefsToStorage();
    }
    appendLog(
      `📂 [批量拆part] 已添加 ${addedCnt} 篇待拆分整稿（队列共 ${store.pmSplitWholeFiles.length} 篇）。`,
    );
    renderSplitQueueTable();
  };

  // ---------------- Bind 6A Controls ----------------

  container
    .querySelector<HTMLButtonElement>("#pm-btn-add-folder")!
    .addEventListener("click", async () => {
      try {
        const dir = await hostBridge.pickLocalFolder({
          title: "选择分篇文件夹（或含多个篇目子文件夹的总目录）",
          defaultDir: store.pmOutputDir || undefined,
        });
        if (!dir) return;
        store.pmOutputDir = dir;
        inputOutDir.value = dir;
        savePrefsToStorage();
        await ingestLocalPathsForMerge([dir], true);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-add-files")!
    .addEventListener("click", async () => {
      try {
        const files = await hostBridge.pickLocalDocxFiles({
          title: "选择待整理/合并的 Part .docx 文档（可多选）",
          defaultDir: store.pmOutputDir || undefined,
        });
        if (!files || files.length === 0) return;
        await ingestLocalPathsForMerge(files, false);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  const bindDropzone = (
    zone: HTMLElement,
    onEnterPick: () => void,
    onDropData: (dt: DataTransfer) => Promise<void>,
  ) => {
    zone.addEventListener("click", onEnterPick);
    zone.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter" || ev.key === " ") {
        ev.preventDefault();
        onEnterPick();
      }
    });
    zone.addEventListener("dragover", (ev) => {
      ev.preventDefault();
      zone.classList.add("pm-dropzone-active");
    });
    zone.addEventListener("dragleave", () => {
      zone.classList.remove("pm-dropzone-active");
    });
    zone.addEventListener("drop", async (ev) => {
      ev.preventDefault();
      zone.classList.remove("pm-dropzone-active");
      if (!ev.dataTransfer || store.pmRunning) return;
      try {
        await onDropData(ev.dataTransfer);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });
  };

  bindDropzone(
    mergeDropzone,
    () => container.querySelector<HTMLButtonElement>("#pm-btn-add-files")!.click(),
    async (dt) => {
      const { localPaths, browserFiles, hadDirectory } = await extractDroppedItems(dt);
      if (localPaths.length > 0) {
        await ingestLocalPathsForMerge(localPaths, hadDirectory);
        return;
      }
      const filtered = hadDirectory
        ? browserFiles.filter((bf) => !isAlreadyMergedTrilingualOrMonoOutput(bf.file.name))
        : browserFiles;
      const docs: PartInputDoc[] = filtered.map((bf) => ({
        id: nextDocId(),
        fileName: bf.file.name,
        parentDir: bf.virtualParentDir,
        getBytes: async () => new Uint8Array(await bf.file.arrayBuffer()),
      }));
      await addDocsToMergeQueue(docs);
    },
  );

  const moveSelectedMergeRows = (delta: -1 | 1) => {
    if (selectedMergeIds.size === 0 || store.pmFiles.length < 2) return;
    const list = [...store.pmFiles];
    if (delta === -1) {
      for (let i = 1; i < list.length; i += 1) {
        if (selectedMergeIds.has(list[i].id) && !selectedMergeIds.has(list[i - 1].id)) {
          [list[i - 1], list[i]] = [list[i], list[i - 1]];
        }
      }
    } else {
      for (let i = list.length - 2; i >= 0; i -= 1) {
        if (selectedMergeIds.has(list[i].id) && !selectedMergeIds.has(list[i + 1].id)) {
          [list[i + 1], list[i]] = [list[i], list[i + 1]];
        }
      }
    }
    store.pmFiles = list;
    store.pmManualOrder = true;
    store.pmForceMergeByFolder = true;
    renderMergeQueueTable();
  };

  container
    .querySelector<HTMLButtonElement>("#pm-btn-move-up")!
    .addEventListener("click", () => moveSelectedMergeRows(-1));
  container
    .querySelector<HTMLButtonElement>("#pm-btn-move-down")!
    .addEventListener("click", () => moveSelectedMergeRows(1));

  container
    .querySelector<HTMLButtonElement>("#pm-btn-auto-sort")!
    .addEventListener("click", () => {
      if (store.pmFiles.length === 0) return;
      store.pmFiles = naturalSortPartItems(store.pmFiles, (d) => d.fileName);
      store.pmManualOrder = false;
      store.pmForceMergeByFolder = false;
      appendLog("🔄 已按章节号与 Part 0..N 自然顺序重新排列列表。");
      renderMergeQueueTable();
    });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-remove-sel")!
    .addEventListener("click", () => {
      if (selectedMergeIds.size === 0) return;
      store.pmFiles = store.pmFiles.filter((d) => !selectedMergeIds.has(d.id));
      selectedMergeIds.clear();
      renderMergeQueueTable();
    });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-clear-all")!
    .addEventListener("click", () => {
      store.pmFiles = [];
      store.pmManualOrder = false;
      store.pmForceMergeByFolder = false;
      selectedMergeIds.clear();
      setStageProgress(
        0,
        "状态: 就绪（拖入分篇文件夹或含多 Part 表格的 .docx 稿件后点击执行）",
      );
      renderMergeQueueTable();
    });

  // Table row click selection, drag-to-reorder & double-click open folder
  mergeTbody.addEventListener("click", (ev) => {
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    if (!tr) return;
    const id = tr.dataset.docId!;
    const idx = Number(tr.dataset.rowIdx ?? 0);
    if (ev.shiftKey && lastClickedMergeIdx >= 0) {
      const lo = Math.min(lastClickedMergeIdx, idx);
      const hi = Math.max(lastClickedMergeIdx, idx);
      if (!ev.ctrlKey && !ev.metaKey) selectedMergeIds.clear();
      for (let k = lo; k <= hi; k += 1) {
        if (store.pmFiles[k]) selectedMergeIds.add(store.pmFiles[k].id);
      }
    } else if (ev.ctrlKey || ev.metaKey) {
      if (selectedMergeIds.has(id)) selectedMergeIds.delete(id);
      else selectedMergeIds.add(id);
      lastClickedMergeIdx = idx;
    } else {
      selectedMergeIds.clear();
      selectedMergeIds.add(id);
      lastClickedMergeIdx = idx;
    }
    renderMergeQueueTable();
  });

  mergeTbody.addEventListener("dblclick", async (ev) => {
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    if (!tr) return;
    const doc = store.pmFiles.find((d) => d.id === tr.dataset.docId);
    if (doc?.filePath) {
      try {
        await hostBridge.openLocalPath(doc.parentDir);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    }
  });

  mergeTbody.addEventListener("dragstart", (ev) => {
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    if (!tr) return;
    draggingDocId = tr.dataset.docId || "";
    if (ev.dataTransfer) {
      ev.dataTransfer.effectAllowed = "move";
      ev.dataTransfer.setData("text/plain", draggingDocId);
    }
  });

  mergeTbody.addEventListener("dragover", (ev) => {
    if (!draggingDocId) return;
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    if (!tr) return;
    ev.preventDefault();
    mergeTbody
      .querySelectorAll(".pm-drag-over")
      .forEach((el) => el.classList.remove("pm-drag-over"));
    tr.classList.add("pm-drag-over");
  });

  mergeTbody.addEventListener("dragleave", (ev) => {
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    tr?.classList.remove("pm-drag-over");
  });

  mergeTbody.addEventListener("drop", (ev) => {
    if (!draggingDocId) return;
    ev.preventDefault();
    mergeTbody
      .querySelectorAll(".pm-drag-over")
      .forEach((el) => el.classList.remove("pm-drag-over"));
    const targetTr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-doc-id]");
    const targetId = targetTr?.dataset.docId || "";
    const fromIdx = store.pmFiles.findIndex((d) => d.id === draggingDocId);
    const toIdx = store.pmFiles.findIndex((d) => d.id === targetId);
    draggingDocId = "";
    if (fromIdx < 0 || toIdx < 0 || fromIdx === toIdx) return;

    const list = [...store.pmFiles];
    const [moved] = list.splice(fromIdx, 1);
    list.splice(toIdx, 0, moved);
    store.pmFiles = list;
    store.pmManualOrder = true;
    store.pmForceMergeByFolder = true;
    selectedMergeIds.clear();
    selectedMergeIds.add(moved.id);
    renderMergeQueueTable();
  });

  mergeTbody.addEventListener("dragend", () => {
    draggingDocId = "";
    mergeTbody
      .querySelectorAll(".pm-drag-over")
      .forEach((el) => el.classList.remove("pm-drag-over"));
  });

  // Output directory & metadata bindings
  inputOutDir.addEventListener("input", () => {
    store.pmOutputDir = inputOutDir.value.trim();
    savePrefsToStorage();
  });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-browse-outdir")!
    .addEventListener("click", async () => {
      try {
        const picked = await hostBridge.pickLocalFolder({
          title: "选择分part整理/合并输出保存目录",
          defaultDir: store.pmOutputDir || undefined,
        });
        if (picked) {
          store.pmOutputDir = picked;
          inputOutDir.value = picked;
          savePrefsToStorage();
        }
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-open-outdir")!
    .addEventListener("click", async () => {
      const target = store.pmOutputDir.trim();
      if (!target) {
        alert("请先选择或填写输出保存目录。");
        return;
      }
      try {
        await hostBridge.openLocalPath(target, true);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  selectLang.addEventListener("change", () => {
    store.pmLangCode = selectLang.value || "AUTO";
    if (store.pmLangCode !== "AUTO") {
      store.pmRecentLangs = recordRecentPartLang(store.pmLangCode, store.pmRecentLangs);
    }
    savePrefsToStorage();
    refreshLangSelectOptions();
    renderMergeQueueTable();
  });

  chkLockLang.addEventListener("change", () => {
    store.pmLockLang = chkLockLang.checked;
    savePrefsToStorage();
  });

  inputTriPrefix.addEventListener("input", () => {
    store.pmTriPrefix = inputTriPrefix.value.trim();
    savePrefsToStorage();
    renderMergeQueueTable();
  });

  inputDate.addEventListener("input", () => {
    store.pmDateYmd = inputDate.value.replace(/\D/g, "").slice(0, 8);
    renderMergeQueueTable();
  });

  selectQuote.addEventListener("change", () => {
    store.pmQuoteMode = (selectQuote.value as PartQuoteMode) || "auto";
    savePrefsToStorage();
  });

  container
    .querySelectorAll<HTMLInputElement>('input[name="pm-output-mode"]')
    .forEach((radio) => {
      radio.addEventListener("change", () => {
        if (radio.checked) {
          store.pmOutputMode = radio.value as PartOutputMode;
          savePrefsToStorage();
          renderMergeQueueTable();
        }
      });
    });

  chkMono.addEventListener("change", () => {
    store.pmExportMonolingual = chkMono.checked;
    savePrefsToStorage();
  });
  chkDelCmts.addEventListener("change", () => {
    store.pmDeleteComments = chkDelCmts.checked;
    savePrefsToStorage();
  });
  chkAi.addEventListener("change", () => {
    store.pmEnableAi = chkAi.checked;
    savePrefsToStorage();
  });
  chkRed.addEventListener("change", () => {
    store.pmSyncRed = chkRed.checked;
    savePrefsToStorage();
  });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-manage-langs")!
    .addEventListener("click", () => {
      openPartMergeLanguageDialog(langDialog, () => {
        refreshLangSelectOptions();
        renderMergeQueueTable();
      });
    });

  container
    .querySelector<HTMLButtonElement>("#pm-btn-clear-log")!
    .addEventListener("click", () => {
      store.pmLogs = [];
      logBox.textContent = "";
    });

  // ---------------- Save Generated Outputs Helper ----------------

  const deliverGeneratedOutputs = async (
    files: PartMergeGeneratedFile[],
    targetDirInputEl: HTMLInputElement,
    getDir: () => string,
    setDir: (v: string) => void,
    zipPrefix: string,
  ): Promise<{ savedOnDiskCount: number; finalDir: string }> => {
    let outDir = getDir().trim();
    if (!outDir) {
      try {
        const picked = await hostBridge.pickLocalFolder({
          title: "请选择输出保存目录",
        });
        if (picked) {
          outDir = picked;
          setDir(picked);
          targetDirInputEl.value = picked;
          savePrefsToStorage();
        }
      } catch {
        // fallback to browser download below
      }
    }

    if (outDir) {
      let savedCnt = 0;
      for (const f of files) {
        await hostBridge.writeLocalOutputFile(outDir, f.relativePath, f.bytes);
        savedCnt += 1;
      }
      return { savedOnDiskCount: savedCnt, finalDir: outDir };
    }

    // Fallback when user cancels native folder picker in browser-only drop mode
    if (files.length === 1) {
      downloadBlobBytes(
        files[0].bytes,
        files[0].fileName,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      );
    } else if (files.length > 1) {
      const zipBytes = await packZipEntries(
        files.map((f) => ({ name: f.relativePath.replace(/\\/g, "/"), data: f.bytes })),
        true,
      );
      downloadBlobBytes(
        zipBytes,
        `${zipPrefix}_${store.pmDateYmd || "导出"}_${files.length}份.zip`,
        "application/zip",
      );
    }
    return { savedOnDiskCount: 0, finalDir: "" };
  };

  // ---------------- Run 6A: Part Merge & Clean ----------------

  btnRunMerge.addEventListener("click", async () => {
    if (store.pmRunning) return;
    if (store.pmFiles.length === 0) {
      alert("请先载入待整理/合并的分part Word 文档或文件夹。");
      return;
    }

    store.pmRunning = true;
    syncFromStore();
    const t0 = performance.now();
    appendLog(
      `\n==================== 开始执行分part稿整理/合并（共 ${store.pmFiles.length} 份） ====================`,
    );

    try {
      // Build AI span aligner if enabled and Gemini API keys are configured
      let aiAligner = undefined;
      if (store.pmEnableAi) {
        if (store.geminiSummary.count > 0) {
          aiAligner = createGeminiPartSpanAligner(
            (payload) => hostBridge.callGeminiStructured(payload),
            {
              model: store.geminiModel || "gemini-3.8-flash",
              rotation: store.geminiRotation || "round_robin",
            },
          );
        } else {
          appendLog(
            "ℹ️ 提示：当前未配置 Gemini API Key，段内复杂局部样式将使用确定性引号锚定 + 本地比例对齐算法（可在右上角「设置与云端库」添加密钥）。",
          );
        }
      }

      const result = await runPartMergePipeline({
        docs: store.pmFiles,
        outputMode: store.pmOutputMode,
        preserveInputOrder: store.pmManualOrder,
        forceMergeByFolder: store.pmForceMergeByFolder,
        langCode: store.pmLangCode,
        triPrefixOverride: store.pmTriPrefix,
        dateYmd: store.pmDateYmd,
        quoteMode: store.pmQuoteMode,
        exportMonolingual: store.pmExportMonolingual,
        deleteComments: store.pmDeleteComments,
        enableAiCol3: store.pmEnableAi,
        syncRed: store.pmSyncRed,
        languages: store.pmLanguages,
        aiAlignSpans: aiAligner,
        onLog: appendLog,
        onProgress: setStageProgress,
      });

      if (result.langCode && result.langCode !== "AUTO") {
        store.pmRecentLangs = recordRecentPartLang(result.langCode, store.pmRecentLangs);
        savePrefsToStorage();
      }

      const delivery = await deliverGeneratedOutputs(
        result.files,
        inputOutDir,
        () => store.pmOutputDir,
        (v) => {
          store.pmOutputDir = v;
        },
        "分part合并定稿",
      );

      const elapsedSec = ((performance.now() - t0) / 1000).toFixed(1);
      if (delivery.savedOnDiskCount > 0) {
        appendLog(`📁 已全部保存至目录：${delivery.finalDir}（耗时 ${elapsedSec}s）`);
        setStageProgress(
          100,
          `整理完成！共输出 ${delivery.savedOnDiskCount} 份文档 → ${delivery.finalDir}（${elapsedSec}s）`,
        );
      } else {
        appendLog(`📦 已通过浏览器下载导出 ${result.files.length} 份文档（耗时 ${elapsedSec}s）`);
        setStageProgress(
          100,
          `整理完成！已下载导出 ${result.files.length} 份文档（${elapsedSec}s）`,
        );
      }

      if (result.retainedComments.length > 0) {
        appendLog(`📌 留审不一致/提示批注汇总：${result.retainedComments.join("；")}`);
      }
      diagLog.info(
        "分part稿整理合并",
        `成功输出 ${result.files.length} 份文档 (${result.langCode})`,
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      appendLog(`❌ 执行出错：${msg}`);
      setStageProgress(0, `状态: 执行出错（${msg}）`);
      alert(msg);
    } finally {
      store.pmRunning = false;
      syncFromStore();
    }
  });

  // ---------------- Bind 6B Controls (批量拆part) ----------------

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-add-files")!
    .addEventListener("click", async () => {
      try {
        const paths = await hostBridge.pickLocalDocxFiles({
          title: "选择待拆分的整篇 .docx 文档（可多选）",
          defaultDir: store.pmSplitOutDir || undefined,
        });
        if (!paths || paths.length === 0) return;
        const scanned = await hostBridge.scanLocalDocxPaths(paths, false);
        addDocsToSplitQueue(
          scanned.files.map((f) => ({
            id: nextDocId(),
            fileName: f.fileName,
            parentDir: f.parentDir,
            filePath: f.filePath,
            getBytes: () => hostBridge.readLocalDocxBytes(f.filePath),
          })),
          scanned.firstDir,
        );
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-add-folder")!
    .addEventListener("click", async () => {
      try {
        const dir = await hostBridge.pickLocalFolder({
          title: "选择待拆分整篇所在的文件夹",
          defaultDir: store.pmSplitOutDir || undefined,
        });
        if (!dir) return;
        const scanned = await hostBridge.scanLocalDocxPaths([dir], false);
        addDocsToSplitQueue(
          scanned.files.map((f) => ({
            id: nextDocId(),
            fileName: f.fileName,
            parentDir: f.parentDir,
            filePath: f.filePath,
            getBytes: () => hostBridge.readLocalDocxBytes(f.filePath),
          })),
          scanned.firstDir,
        );
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  bindDropzone(
    splitDropzone,
    () => container.querySelector<HTMLButtonElement>("#pm-split-btn-add-files")!.click(),
    async (dt) => {
      const { localPaths, browserFiles } = await extractDroppedItems(dt);
      if (localPaths.length > 0) {
        const scanned = await hostBridge.scanLocalDocxPaths(localPaths, false);
        addDocsToSplitQueue(
          scanned.files.map((f) => ({
            id: nextDocId(),
            fileName: f.fileName,
            parentDir: f.parentDir,
            filePath: f.filePath,
            getBytes: () => hostBridge.readLocalDocxBytes(f.filePath),
          })),
          scanned.firstDir,
        );
        return;
      }
      addDocsToSplitQueue(
        browserFiles.map((bf) => ({
          id: nextDocId(),
          fileName: bf.file.name,
          parentDir: bf.virtualParentDir,
          getBytes: async () => new Uint8Array(await bf.file.arrayBuffer()),
        })),
      );
    },
  );

  splitTbody.addEventListener("click", (ev) => {
    const tr = (ev.target as HTMLElement).closest<HTMLTableRowElement>("tr[data-split-id]");
    if (!tr) return;
    const id = tr.dataset.splitId!;
    const idx = Number(tr.dataset.rowIdx ?? 0);
    if (ev.shiftKey && lastClickedSplitIdx >= 0) {
      const lo = Math.min(lastClickedSplitIdx, idx);
      const hi = Math.max(lastClickedSplitIdx, idx);
      if (!ev.ctrlKey && !ev.metaKey) selectedSplitIds.clear();
      for (let k = lo; k <= hi; k += 1) {
        if (store.pmSplitWholeFiles[k]) selectedSplitIds.add(store.pmSplitWholeFiles[k].id);
      }
    } else if (ev.ctrlKey || ev.metaKey) {
      if (selectedSplitIds.has(id)) selectedSplitIds.delete(id);
      else selectedSplitIds.add(id);
      lastClickedSplitIdx = idx;
    } else {
      selectedSplitIds.clear();
      selectedSplitIds.add(id);
      lastClickedSplitIdx = idx;
    }
    renderSplitQueueTable();
  });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-remove-sel")!
    .addEventListener("click", () => {
      if (selectedSplitIds.size === 0) return;
      store.pmSplitWholeFiles = store.pmSplitWholeFiles.filter(
        (d) => !selectedSplitIds.has(d.id),
      );
      selectedSplitIds.clear();
      renderSplitQueueTable();
    });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-clear-all")!
    .addEventListener("click", () => {
      store.pmSplitWholeFiles = [];
      selectedSplitIds.clear();
      renderSplitQueueTable();
    });

  inputSplitRefDir.addEventListener("input", () => {
    store.pmSplitRefDir = inputSplitRefDir.value.trim();
    store.pmSplitRefFiles = [];
    savePrefsToStorage();
    renderSplitQueueTable();
  });

  // Also allow dragging a reference folder directly onto inputSplitRefDir!
  inputSplitRefDir.addEventListener("dragover", (ev) => ev.preventDefault());
  inputSplitRefDir.addEventListener("drop", async (ev) => {
    ev.preventDefault();
    if (!ev.dataTransfer) return;
    const { localPaths, browserFiles } = await extractDroppedItems(ev.dataTransfer);
    if (localPaths.length > 0) {
      store.pmSplitRefDir = localPaths[0];
      store.pmSplitRefFiles = [];
      inputSplitRefDir.value = localPaths[0];
      savePrefsToStorage();
      renderSplitQueueTable();
    } else if (browserFiles.length > 0) {
      store.pmSplitRefFiles = browserFiles.map((bf) => ({
        id: nextDocId(),
        fileName: bf.file.name,
        parentDir: bf.virtualParentDir,
        getBytes: async () => new Uint8Array(await bf.file.arrayBuffer()),
      }));
      store.pmSplitRefDir = `[已拖入 ${browserFiles.length} 份参考分part]`;
      inputSplitRefDir.value = store.pmSplitRefDir;
      renderSplitQueueTable();
    }
  });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-browse-ref")!
    .addEventListener("click", async () => {
      try {
        const picked = await hostBridge.pickLocalFolder({
          title: "选择旧分part参考目录（含各篇旧分part .docx）",
          defaultDir: store.pmSplitRefDir || undefined,
        });
        if (picked) {
          store.pmSplitRefDir = picked;
          store.pmSplitRefFiles = [];
          inputSplitRefDir.value = picked;
          savePrefsToStorage();
          renderSplitQueueTable();
        }
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  inputSplitOutDir.addEventListener("input", () => {
    store.pmSplitOutDir = inputSplitOutDir.value.trim();
    savePrefsToStorage();
  });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-browse-out")!
    .addEventListener("click", async () => {
      try {
        const picked = await hostBridge.pickLocalFolder({
          title: "选择拆part输出保存目录",
          defaultDir: store.pmSplitOutDir || undefined,
        });
        if (picked) {
          store.pmSplitOutDir = picked;
          inputSplitOutDir.value = picked;
          savePrefsToStorage();
        }
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  container
    .querySelector<HTMLButtonElement>("#pm-split-btn-open-out")!
    .addEventListener("click", async () => {
      const target = store.pmSplitOutDir.trim();
      if (!target) {
        alert("请先选择或填写拆part输出目录。");
        return;
      }
      try {
        await hostBridge.openLocalPath(target, true);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

  inputSplitDate.addEventListener("input", () => {
    store.pmSplitDateYmd = inputSplitDate.value.replace(/\D/g, "").slice(0, 8);
  });

  btnRunSplit.addEventListener("click", async () => {
    if (store.pmRunning) return;
    if (store.pmSplitWholeFiles.length === 0) {
      alert("请先添加待拆分的整篇 .docx 文档。");
      return;
    }
    if (!store.pmSplitRefDir.trim() && store.pmSplitRefFiles.length === 0) {
      alert("请先指定「旧分part参考目录」。");
      return;
    }

    store.pmRunning = true;
    syncFromStore();
    const t0 = performance.now();
    appendLog(
      `\n==================== 开始批量按参考稿拆分为分part（共 ${store.pmSplitWholeFiles.length} 篇整稿） ====================`,
    );

    try {
      let refDocs = store.pmSplitRefFiles;
      if (refDocs.length === 0) {
        const scannedRefs = await hostBridge.scanLocalDocxPaths(
          [store.pmSplitRefDir.trim()],
          false,
        );
        refDocs = scannedRefs.files.map((f) => ({
          id: nextDocId(),
          fileName: f.fileName,
          parentDir: f.parentDir,
          filePath: f.filePath,
          getBytes: () => hostBridge.readLocalDocxBytes(f.filePath),
        }));
      }

      const splitRes = await splitWholeArticlesByReferenceParts({
        wholeDocs: store.pmSplitWholeFiles,
        referenceDocs: refDocs,
        dateYmd: store.pmSplitDateYmd,
        onLog: appendLog,
        onProgress: setStageProgress,
      });

      if (splitRes.files.length > 0) {
        const delivery = await deliverGeneratedOutputs(
          splitRes.files,
          inputSplitOutDir,
          () => store.pmSplitOutDir,
          (v) => {
            store.pmSplitOutDir = v;
          },
          "批量拆part输出",
        );
        const elapsedSec = ((performance.now() - t0) / 1000).toFixed(1);
        if (delivery.savedOnDiskCount > 0) {
          appendLog(
            `📁 已在输出目录创建 ${splitRes.articleFolders.length} 个篇目子文件夹（共 ${delivery.savedOnDiskCount} 份分part文档）：${delivery.finalDir}（耗时 ${elapsedSec}s）`,
          );
          setStageProgress(
            100,
            `批量拆part完成！共输出 ${delivery.savedOnDiskCount} 份分part文档 → ${delivery.finalDir}`,
          );
        } else {
          appendLog(`📦 已打包下载 ${splitRes.files.length} 份分part文档（耗时 ${elapsedSec}s）`);
        }
      }

      if (splitRes.unmatchedArticles.length > 0) {
        appendLog(`⚠️ 未匹配到参考组的整篇：${splitRes.unmatchedArticles.join("、")}`);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      appendLog(`❌ 批量拆part出错：${msg}`);
      setStageProgress(0, `状态: 执行出错（${msg}）`);
      alert(msg);
    } finally {
      store.pmRunning = false;
      syncFromStore();
    }
  });

  mountedCtrl = { container, syncFromStore };
  syncFromStore();
}

// ---------------- Language & Font Typography Management Modal Dialog ----------------

export function openPartMergeLanguageDialog(
  dlg: HTMLDialogElement,
  onChanged: () => void,
): void {
  let editingCode = "";

  const renderModal = () => {
    dlg.innerHTML = `
      <div class="dialog-header">
        <h2 class="dialog-title" id="dlg-pm-lang-title">管理语种、标准字体与字号行距（分part整理/合并）</h2>
        <button type="button" class="btn btn-compact" id="pm-dlg-close-top" aria-label="关闭语种管理窗口">
          ${icons.close}
        </button>
      </div>

      <div class="dialog-body">
        <p class="field-hint" style="margin: 0">
          点亮左侧 ★ 可将常用语种置顶到下拉框最上方；点击任意行可在下方编辑标准字体、三语前缀或自定义字号/行距（例如泰语 Angsana New 18/16/14pt）。留空字号则采用默认 14/12/10.5pt 与固定 20 磅行距。
        </p>

        <div class="pm-lang-table-wrap">
          <table class="spec-table pm-lang-table">
            <caption class="sr-only">分part合并支持的目标语种与字体字号配置表</caption>
            <thead>
              <tr>
                <th scope="col">常用</th>
                <th scope="col">代码</th>
                <th scope="col">语种名称</th>
                <th scope="col">标准字体</th>
                <th scope="col">三语前缀</th>
                <th scope="col">字号(标题/正文/摘自pt)</th>
                <th scope="col">行距(磅)</th>
                <th scope="col">识别关键词</th>
              </tr>
            </thead>
            <tbody id="pm-lang-tbody">
              ${store.pmLanguages
                .map((e) => {
                  const active = e.code === editingCode;
                  const szText = `${e.titlePt ?? DEFAULT_TITLE_PT} / ${e.bodyPt ?? DEFAULT_BODY_PT} / ${e.citationPt ?? DEFAULT_CITATION_PT}`;
                  const lineText = `${e.linePt ?? DEFAULT_LINE_PT}`;
                  const pfx = getPartMergeTriPrefix(e.code, store.pmLanguages);
                  return `
                    <tr class="pm-lang-row ${active ? "pm-row-selected" : ""}" data-code="${esc(e.code)}">
                      <td>
                        <button
                          type="button"
                          class="pm-star-btn"
                          data-star-code="${esc(e.code)}"
                          aria-pressed="${Boolean(e.favorite)}"
                          aria-label="切换 ${esc(e.name)} 常用置顶"
                        >${e.favorite ? "★" : "☆"}</button>
                      </td>
                      <td class="mono-cell">${esc(e.code)}</td>
                      <td>${esc(e.name)}</td>
                      <td>${esc(e.font || "（保持原字体）")}</td>
                      <td>${esc(pfx)}</td>
                      <td class="mono-cell">${esc(szText)}</td>
                      <td class="mono-cell">${esc(lineText)}</td>
                      <td>${esc(e.keywords.join(", "))}</td>
                    </tr>
                  `;
                })
                .join("")}
            </tbody>
          </table>
        </div>

        <form id="pm-lang-edit-form" class="pm-lang-form">
          <div class="col-grid-4">
            <div class="field-group">
              <label class="field-label" for="pm-lf-code">语种代码 (如 FR/TH)</label>
              <input type="text" id="pm-lf-code" class="text-input mono-input" required maxlength="8" placeholder="例如 TH" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-name">中文名称</label>
              <input type="text" id="pm-lf-name" class="text-input" required placeholder="例如 泰语" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-font">第 3 列标准字体</label>
              <input type="text" id="pm-lf-font" class="text-input" list="pm-standard-fonts-list" placeholder="例如 Georgia / Angsana New" />
              <datalist id="pm-standard-fonts-list">
                ${COMMON_STANDARD_FONTS.map((f) => `<option value="${esc(f)}"></option>`).join("")}
              </datalist>
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-prefix">默认三语前缀</label>
              <input type="text" id="pm-lf-prefix" class="text-input" placeholder="例如 中英泰（可留空自动推导）" />
            </div>
          </div>

          <div class="col-grid-5">
            <div class="field-group">
              <label class="field-label" for="pm-lf-title-pt">标题字号 (pt)</label>
              <input type="number" step="0.5" min="8" max="36" id="pm-lf-title-pt" class="text-input mono-input" placeholder="${DEFAULT_TITLE_PT}" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-body-pt">正文字号 (pt)</label>
              <input type="number" step="0.5" min="8" max="36" id="pm-lf-body-pt" class="text-input mono-input" placeholder="${DEFAULT_BODY_PT}" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-cit-pt">摘自字号 (pt)</label>
              <input type="number" step="0.5" min="7" max="32" id="pm-lf-cit-pt" class="text-input mono-input" placeholder="${DEFAULT_CITATION_PT}" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-line-pt">固定行距 (磅)</label>
              <input type="number" step="0.5" min="12" max="48" id="pm-lf-line-pt" class="text-input mono-input" placeholder="${DEFAULT_LINE_PT}" />
            </div>
            <div class="field-group">
              <label class="field-label" for="pm-lf-kws">识别关键词（逗号分隔）</label>
              <input type="text" id="pm-lf-kws" class="text-input" placeholder="泰语, 中英泰" />
            </div>
          </div>

          <div class="btn-row-compact">
            <button type="submit" class="btn btn-primary btn-compact">新增 / 保存修改</button>
            <button type="button" class="btn btn-compact" id="pm-lf-delete" ${editingCode ? "" : "disabled"}>删除选中语种</button>
            <button type="button" class="btn btn-compact" id="pm-lf-reset">恢复内置 49 语种默认设置</button>
          </div>
        </form>
      </div>

      <div class="dialog-footer">
        <button type="button" class="btn btn-primary" id="pm-dlg-done">完成并关闭</button>
      </div>
    `;

    const fCode = dlg.querySelector<HTMLInputElement>("#pm-lf-code")!;
    const fName = dlg.querySelector<HTMLInputElement>("#pm-lf-name")!;
    const fFont = dlg.querySelector<HTMLInputElement>("#pm-lf-font")!;
    const fPrefix = dlg.querySelector<HTMLInputElement>("#pm-lf-prefix")!;
    const fTitlePt = dlg.querySelector<HTMLInputElement>("#pm-lf-title-pt")!;
    const fBodyPt = dlg.querySelector<HTMLInputElement>("#pm-lf-body-pt")!;
    const fCitPt = dlg.querySelector<HTMLInputElement>("#pm-lf-cit-pt")!;
    const fLinePt = dlg.querySelector<HTMLInputElement>("#pm-lf-line-pt")!;
    const fKws = dlg.querySelector<HTMLInputElement>("#pm-lf-kws")!;

    const populateForm = (entry: PartMergeLangEntry | undefined) => {
      if (!entry) return;
      fCode.value = entry.code;
      fName.value = entry.name;
      fFont.value = entry.font;
      fPrefix.value = entry.triPrefix || "";
      fTitlePt.value = entry.titlePt !== undefined ? String(entry.titlePt) : "";
      fBodyPt.value = entry.bodyPt !== undefined ? String(entry.bodyPt) : "";
      fCitPt.value = entry.citationPt !== undefined ? String(entry.citationPt) : "";
      fLinePt.value = entry.linePt !== undefined ? String(entry.linePt) : "";
      fKws.value = entry.keywords.join(", ");
    };

    if (editingCode) {
      populateForm(store.pmLanguages.find((x) => x.code === editingCode));
    }

    dlg.querySelectorAll<HTMLButtonElement>("[data-star-code]").forEach((starBtn) => {
      starBtn.addEventListener("click", (ev) => {
        ev.stopPropagation();
        const c = starBtn.dataset.starCode!;
        const target = store.pmLanguages.find((x) => x.code === c);
        if (target) {
          target.favorite = !target.favorite;
          savePrefsToStorage();
          onChanged();
          renderModal();
        }
      });
    });

    dlg.querySelectorAll<HTMLTableRowElement>("tr[data-code]").forEach((row) => {
      row.addEventListener("click", () => {
        editingCode = row.dataset.code || "";
        renderModal();
      });
    });

    dlg.querySelector<HTMLFormElement>("#pm-lang-edit-form")!.addEventListener("submit", (ev) => {
      ev.preventDefault();
      const code = fCode.value.trim().toUpperCase().replace(/[^A-Z0-9_-]/g, "");
      const name = fName.value.trim();
      if (!code || !name) return;

      const parseOptNum = (raw: string): number | undefined => {
        const v = Number.parseFloat(raw);
        return Number.isFinite(v) && v > 0 ? v : undefined;
      };

      const existingIdx = store.pmLanguages.findIndex((x) => x.code === code);
      const entry: PartMergeLangEntry = {
        code,
        name,
        font: fFont.value.trim(),
        keywords: buildKeywordsList(name, fKws.value),
        favorite: existingIdx >= 0 ? store.pmLanguages[existingIdx].favorite : false,
        ...(fPrefix.value.trim() ? { triPrefix: fPrefix.value.trim() } : {}),
        ...(parseOptNum(fTitlePt.value) ? { titlePt: parseOptNum(fTitlePt.value) } : {}),
        ...(parseOptNum(fBodyPt.value) ? { bodyPt: parseOptNum(fBodyPt.value) } : {}),
        ...(parseOptNum(fCitPt.value) ? { citationPt: parseOptNum(fCitPt.value) } : {}),
        ...(parseOptNum(fLinePt.value) ? { linePt: parseOptNum(fLinePt.value) } : {}),
      };

      if (existingIdx >= 0) {
        store.pmLanguages[existingIdx] = entry;
      } else {
        store.pmLanguages.unshift(entry);
      }
      editingCode = code;
      savePrefsToStorage();
      onChanged();
      renderModal();
    });

    dlg.querySelector<HTMLButtonElement>("#pm-lf-delete")?.addEventListener("click", () => {
      if (!editingCode) return;
      store.pmLanguages = store.pmLanguages.filter((x) => x.code !== editingCode);
      editingCode = "";
      savePrefsToStorage();
      onChanged();
      renderModal();
    });

    dlg.querySelector<HTMLButtonElement>("#pm-lf-reset")?.addEventListener("click", () => {
      store.pmLanguages = cloneDefaultPartMergeLanguages();
      editingCode = "";
      savePrefsToStorage();
      onChanged();
      renderModal();
    });

    const closeModal = () => dlg.close();
    dlg.querySelector<HTMLButtonElement>("#pm-dlg-close-top")!.addEventListener("click", closeModal);
    dlg.querySelector<HTMLButtonElement>("#pm-dlg-done")!.addEventListener("click", closeModal);
  };

  renderModal();
  if (!dlg.open) {
    dlg.showModal();
  }
}
