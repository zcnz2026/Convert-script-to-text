import { resolveDefaultHandoffPrefix } from "../catalog/handoff-presets";
import type { ProxyVoiceMode } from "../catalog/host-gender-presets";
import { resolvePunctuationRule } from "../catalog/lang-presets";
import { getLanguageTypographySpec } from "../catalog/special-rules";
import { diagLog } from "../platform/diag-log";
import type {
  ExtractScriptureMode,
  ReportKind,
  TrilingualUpdateColumnScope,
  TrilingualUpdateMode,
} from "../workflows/types";
import { icons } from "./icons";
import { getAllLanguageNames, store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export interface SetupPanelCallbacks {
  onChangeLanguage: (lang: string) => void;
  onLoadCloudCatalog: () => void;
  onUploadScriptFile: (target: "s2a" | "tu" | "report" | "ytb", file: File) => void;
  onFetchScriptUrl: (target: "s2a" | "tu" | "report" | "ytb", url: string) => void;
  onChangeScriptSheet: (target: "s2a" | "tu" | "report" | "ytb", sheetName: string) => void;
  onUploadDocxFile: (target: "s2aTemplate" | "tuOld" | "tuBase" | "reportDocx" | "esDocx", file: File) => void;
  onChangeTuColumnScope: (scope: TrilingualUpdateColumnScope) => void;
  onChangeTuMode: (mode: TrilingualUpdateMode) => void;
  onChangeReportKind: (kind: ReportKind) => void;
  onChangeHostGender: (gender: "female" | "male" | "auto") => void;
  onChangeProxyMode: (mode: ProxyVoiceMode) => void;
  onToggleDropEnglish: (drop: boolean) => void;
  onChangeEsMode: (mode: ExtractScriptureMode) => void;
  onUploadHandoffSources: (files: FileList) => void;
  onFetchHandoffSourceUrls: (urlsText: string) => void;
  onRemoveHandoffSource: (scriptId: string) => void;
  onClearHandoffSources: () => void;
  onToggleHandoffLang: (langName: string, checked: boolean) => void;
  onSetAllHandoffLangs: (selectAll: boolean) => void;
  onChangeHandoffLangSearch: (q: string) => void;
  onUploadHandoffTemplate: (langName: string, file: File) => void;
  onClearHandoffTemplate: (langName: string) => void;
  onChangeHandoffDate: (ymd: string) => void;
  onRunActiveWorkflow: () => void;
}

function renderSheetPicker(
  id: string,
  sheets: Array<{ name: string }>,
  selected: string,
): string {
  if (sheets.length <= 1) return "";
  return `
    <div class="field-group">
      <label class="field-label" for="${id}">选择工作表 (Sheet)</label>
      <select id="${id}" class="select-input">
        ${sheets
          .map(
            (s) =>
              `<option value="${esc(s.name)}" ${s.name === selected ? "selected" : ""}>${esc(s.name)}</option>`,
          )
          .join("")}
      </select>
    </div>
  `;
}

function renderDocxSlot(
  inputId: string,
  label: string,
  loadedName?: string,
  rowCount?: number,
  colCount?: number,
  emptyBadge = "必选",
): string {
  const status = loadedName
    ? `已加载：${loadedName}（${rowCount ?? 0} 行 · ${colCount ?? 0} 列）`
    : "尚未选择 .docx 文件";
  return `
    <div class="field-group">
      <div class="field-label-row">
        <label class="field-label" for="${inputId}">${esc(label)}</label>
      </div>
      <label class="btn btn-block" for="${inputId}" style="justify-content:space-between;">
        <span>${icons.upload} 选择 Word (.docx)</span>
        <span class="field-hint">${loadedName ? "已就绪" : esc(emptyBadge)}</span>
      </label>
      <input id="${inputId}" type="file" accept=".docx" hidden />
      <div class="field-hint">${esc(status)}</div>
    </div>
  `;
}

function renderScriptSlot(
  prefix: "s2a" | "tu" | "report" | "ytb",
  label: string,
  urlVal: string,
  fileName?: string,
  rowCount?: number,
  sheets: Array<{ name: string }> = [],
  selectedSheet = "",
): string {
  return `
    <div class="field-group">
      <label class="field-label" for="file-${prefix}-script">${esc(label)}</label>
      <div style="display:flex;gap:0.4rem;">
        <label class="btn" for="file-${prefix}-script" style="flex:1;">
          ${icons.upload} 上传 .xlsx / .csv
        </label>
        <input id="file-${prefix}-script" type="file" accept=".xlsx,.csv" hidden />
      </div>
      <div style="display:flex;gap:0.4rem;">
        <input
          id="url-${prefix}-script"
          type="text"
          class="text-input"
          placeholder="或粘贴 Google 表格链接..."
          value="${esc(urlVal)}"
        />
        <button type="button" id="btn-fetch-${prefix}-script" class="btn">拉取</button>
      </div>
      <div class="field-hint">${
        fileName
          ? `已加载：${esc(fileName)}（${rowCount ?? 0} 行）`
          : "支持本地上传或通过已授权 Google 账号直接拉取"
      }</div>
      ${renderSheetPicker(`sheet-${prefix}-select`, sheets, selectedSheet)}
    </div>
  `;
}

export function renderSetupPanel(
  container: HTMLElement,
  callbacks: SetupPanelCallbacks,
): void {
  const langs = getAllLanguageNames();
  const rule = resolvePunctuationRule(store.targetLanguage, store.customRules);
  const typo = getLanguageTypographySpec(rule.langCode);
  const catalogLoaded = Boolean(store.catalogsByLang[store.targetLanguage]);
  const qOv = store.quickLangOverrides[rule.langName] || store.quickLangOverrides[store.targetLanguage];
  const hasCloudSource = Boolean(
    store.cloudConfig ||
      store.taskMasterLinks[rule.langCode] ||
      qOv?.articleCatalogUrl ||
      qOv?.hymnSheetUrl ||
      qOv?.bibleSheetUrl,
  );

  let tabSpecificHtml = "";

  if (store.activeTab === "script-to-article") {
    tabSpecificHtml = `
      <div class="rail-section">
        <h2 class="section-heading">1. 剧转文输入</h2>
        ${renderScriptSlot(
          "s2a",
          "剧本表格（.xlsx / .csv / Google Sheet）",
          store.s2aScriptUrl,
          store.s2aScript?.fileName,
          store.s2aScript?.scriptDoc.rows.length,
          store.s2aScript?.sheets,
          store.s2aScript?.selectedSheetName,
        )}
        ${renderDocxSlot(
          "file-s2a-docx",
          "中英底稿 Word（2 列表格）",
          store.s2aTemplateDocx?.fileName,
          store.s2aTemplateDocx?.doc.rows.length,
          store.s2aTemplateDocx?.doc.tableColumnCount,
        )}
        <label style="display:flex;align-items:center;gap:0.45rem;font-size:0.82rem;cursor:pointer;">
          <input type="checkbox" id="chk-drop-english" ${store.s2aDropEnglishColumn ? "checked" : ""} />
          <span>导出时删掉英文列（如韩语仅保留中/外两列）</span>
        </label>
      </div>
    `;
  } else if (store.activeTab === "trilingual-update") {
    const isFull = store.tuMode === "dialogue_and_scripture";
    const scope = store.tuColumnScope;
    const isZhEnGroup = scope === "zh_en" || scope === "en_only";
    const scopeHint =
      scope === "target_only"
        ? "3 列三语稿：中文列与英文列均锁定保持原样不改动，仅更新第 3 列外文，导出 3 列三语 Word。"
        : scope === "en_only"
          ? "2 列中英稿（只传一份）：中文列锁定不改动，仅更新英文列，导出 2 列中英 Word。"
          : scope === "zh_en"
            ? "2 列中英稿（只传一份）：中文列与英文列同时更新，导出 2 列中英 Word。"
            : "3 列三语稿：中文、英文、外文三列全部同步到最新单篇/剧本，导出 3 列三语 Word。";
    tabSpecificHtml = `
      <div class="rail-section">
        <h2 class="section-heading">2. 更新范围与类型</h2>
        <div class="field-group">
          <label class="field-label">更新语种列范围</label>
          <div class="segmented-group" role="group" aria-label="更新语种列范围" style="width:100%;">
            <button
              type="button"
              class="seg-option"
              data-tu-scope="zh_en_target"
              aria-pressed="${scope === "zh_en_target"}"
              style="flex:1;"
            >中英外</button>
            <button
              type="button"
              class="seg-option"
              data-tu-scope="target_only"
              aria-pressed="${scope === "target_only"}"
              style="flex:1;"
            >只更外文(中英不更)</button>
            <button
              type="button"
              class="seg-option"
              data-tu-scope="${scope === "zh_en" ? "zh_en" : "en_only"}"
              data-tu-zh-en-entry="1"
              aria-pressed="${isZhEnGroup}"
              style="flex:1;"
            >中英</button>
          </div>
          ${
            isZhEnGroup
              ? `
                <div class="segmented-group" role="group" aria-label="中英稿中文列是否更新" style="width:100%;margin-top:0.35rem;">
                  <button
                    type="button"
                    class="seg-option"
                    data-tu-scope="en_only"
                    aria-pressed="${scope === "en_only"}"
                    style="flex:1;"
                  >只更新英文(中文不动)</button>
                  <button
                    type="button"
                    class="seg-option"
                    data-tu-scope="zh_en"
                    aria-pressed="${scope === "zh_en"}"
                    style="flex:1;"
                  >中文+英文一起更</button>
                </div>
              `
              : ""
          }
          <div class="field-hint">${esc(scopeHint)}</div>
        </div>
        <div class="field-group">
          <label class="field-label">更新内容类型</label>
          <div class="segmented-group" role="group" aria-label="更新内容类型" style="width:100%;">
            <button
              type="button"
              class="seg-option"
              data-tu-mode="scripture_only"
              aria-pressed="${!isFull}"
              style="flex:1;"
            >只更新神话和摘自</button>
            <button
              type="button"
              class="seg-option"
              data-tu-mode="dialogue_and_scripture"
              aria-pressed="${isFull}"
              style="flex:1;"
            >完整更新台词和神话和摘自</button>
          </div>
          <div class="field-hint">${
            isFull
              ? "先对照新剧本更新变动的台词（黑字），再更新蓝色神话、经文、诗歌与摘自。"
              : "仅更新蓝色神话、诗歌、经文及摘自；台词保持旧稿不变。"
          }</div>
        </div>
        ${
          isZhEnGroup
            ? renderDocxSlot(
                "file-tu-old-docx",
                "旧中英稿 Word（2 列 · 只传一份）",
                store.tuOldDocx?.fileName,
                store.tuOldDocx?.doc.rows.length,
                store.tuOldDocx?.doc.tableColumnCount,
              )
            : `
                ${renderDocxSlot(
                  "file-tu-old-docx",
                  "旧三语稿 Word（3 列）",
                  store.tuOldDocx?.fileName,
                  store.tuOldDocx?.doc.rows.length,
                  store.tuOldDocx?.doc.tableColumnCount,
                )}
                ${renderDocxSlot(
                  "file-tu-base-docx",
                  "中英底稿 Word（用于核查截取/改主语）",
                  store.tuBaseDocx?.fileName,
                  store.tuBaseDocx?.doc.rows.length,
                  store.tuBaseDocx?.doc.tableColumnCount,
                  "建议/可选",
                )}
              `
        }
        ${
          isFull
            ? renderScriptSlot(
                "tu",
                "新版剧本表格（更新台词依据）",
                store.tuScriptUrl,
                store.tuNewScript?.fileName,
                store.tuNewScript?.scriptDoc.rows.length,
                store.tuNewScript?.sheets,
                store.tuNewScript?.selectedSheetName,
              )
            : ""
        }
      </div>
    `;
  } else if (store.activeTab === "report-to-article") {
    tabSpecificHtml = `
      <div class="rail-section">
        <h2 class="section-heading">3. 报道转文配置</h2>
        <div class="field-group">
          <label class="field-label">报道类型</label>
          <div class="segmented-group" style="width:100%;">
            <button type="button" class="seg-option" data-report-kind="interview" aria-pressed="${store.reportKind === "interview"}" style="flex:1;">专访</button>
            <button type="button" class="seg-option" data-report-kind="church_life" aria-pressed="${store.reportKind === "church_life"}" style="flex:1;">教会生活</button>
            <button type="button" class="seg-option" data-report-kind="persecution" aria-pressed="${store.reportKind === "persecution"}" style="flex:1;">迫害报道</button>
          </div>
        </div>
        <div class="field-group">
          <label class="field-label">主持人性别（阴阳性前缀）</label>
          <div class="segmented-group" style="width:100%;">
            <button type="button" class="seg-option" data-host-gender="auto" aria-pressed="${store.reportHostGender === "auto"}" style="flex:1;">自动识别</button>
            <button type="button" class="seg-option" data-host-gender="female" aria-pressed="${store.reportHostGender === "female"}" style="flex:1;">女主播</button>
            <button type="button" class="seg-option" data-host-gender="male" aria-pressed="${store.reportHostGender === "male"}" style="flex:1;">男主播</button>
          </div>
        </div>
        <div class="field-group">
          <label class="field-label">海外代讲声明（受访人性别/人数）</label>
          <div class="segmented-group" style="width:100%;">
            <button type="button" class="seg-option" data-proxy-mode="none" aria-pressed="${store.reportProxyMode === "none"}" style="flex:1;">保留原样</button>
            <button type="button" class="seg-option" data-proxy-mode="female" aria-pressed="${store.reportProxyMode === "female"}" style="flex:1;">1姊妹</button>
            <button type="button" class="seg-option" data-proxy-mode="male" aria-pressed="${store.reportProxyMode === "male"}" style="flex:1;">1弟兄</button>
            <button type="button" class="seg-option" data-proxy-mode="plural" aria-pressed="${store.reportProxyMode === "plural"}" style="flex:1;">多人</button>
          </div>
        </div>
        ${renderScriptSlot(
          "report",
          "报道剧本（.csv / .xlsx / Google Sheet）",
          store.reportScriptUrl,
          store.reportScript?.fileName,
          store.reportScript?.scriptDoc.rows.length,
          store.reportScript?.sheets,
          store.reportScript?.selectedSheetName,
        )}
        ${renderDocxSlot(
          "file-report-docx",
          "中英稿 Word",
          store.reportDocx?.fileName,
          store.reportDocx?.doc.rows.length,
          store.reportDocx?.doc.tableColumnCount,
        )}
      </div>
    `;
  } else if (store.activeTab === "extract-scripture") {
    const isYtb = store.esMode === "ytb_excerpts";
    tabSpecificHtml = `
      <div class="rail-section">
        <h2 class="section-heading">4. 摘神话与圣经章节</h2>
        <div class="field-group">
          <div class="segmented-group" style="width:100%;">
            <button type="button" class="seg-option" data-es-mode="fellowship_doc" aria-pressed="${!isYtb}" style="flex:1;">交通或报道 Word</button>
            <button type="button" class="seg-option" data-es-mode="ytb_excerpts" aria-pressed="${isYtb}" style="flex:1;">YTB 选段表格</button>
          </div>
          <div class="field-hint">${
            isYtb
              ? "从中文/英文选段表批量提取摘自与单篇正文，按语种格式拼装外文列。"
              : "仅提取第 3 列神话、诗歌与圣经经文；所有人话（含蓝字标题/主播）自动跳过留空。"
          }</div>
        </div>
        ${
          isYtb
            ? renderScriptSlot(
                "ytb",
                "YTB 选段表格（.xlsx / .csv / Google Sheet）",
                store.esYtbUrl,
                store.esYtbFileName,
                store.esYtbSheets.find((s) => s.name === store.esYtbSelectedSheet)?.rows.length,
                store.esYtbSheets,
                store.esYtbSelectedSheet,
              )
            : renderDocxSlot(
                "file-es-docx",
                "交通/报道底稿 Word（第 3 列待填）",
                store.esDocx?.fileName,
                store.esDocx?.doc.rows.length,
                store.esDocx?.doc.tableColumnCount,
              )
        }
      </div>
    `;
  } else {
    const candidateLangs = langs.filter((l) => resolvePunctuationRule(l, store.customRules).langCode !== "en");
    const qSearch = store.hoLangSearch.trim().toLowerCase();
    const visibleLangs = qSearch
      ? candidateLangs.filter((l) => {
          const r = resolvePunctuationRule(l, store.customRules);
          const pfx = resolveDefaultHandoffPrefix(l).toLowerCase();
          return (
            l.toLowerCase().includes(qSearch) ||
            r.langCode.toLowerCase().includes(qSearch) ||
            pfx.includes(qSearch)
          );
        })
      : candidateLangs;

    tabSpecificHtml = `
      <div class="rail-section">
        <div class="field-label-row">
          <h2 class="section-heading" style="margin:0;">① 中英源剧本（可批量导入多份）</h2>
          ${
            store.hoSources.length > 0
              ? `<button type="button" id="btn-ho-clear-sources" class="btn btn-compact" style="font-size:0.74rem;">清空 (${store.hoSources.length})</button>`
              : ""
          }
        </div>
        <div class="field-group">
          <label class="btn btn-block" for="file-ho-sources" style="justify-content:center;">
            ${icons.upload} 批量选择中英剧本 (.xlsx 可多选)
          </label>
          <input id="file-ho-sources" type="file" accept=".xlsx" multiple hidden />
        </div>
        <div class="field-group">
          <textarea
            id="url-ho-sources"
            class="text-area"
            rows="2"
            placeholder="或每行粘贴一个中英源剧本 Google 表格链接..."
            style="font-size:0.78rem;min-block-size:52px;"
          >${esc(store.hoSourceUrlsText)}</textarea>
          <button type="button" id="btn-ho-fetch-urls" class="btn btn-compact" style="align-self:flex-end;">
            ${icons.cloudSync} 批量拉取在线源剧本
          </button>
        </div>
        ${
          store.hoSources.length === 0
            ? `<div class="field-hint">尚未导入源剧本（支持同时导入多篇中英剧本批量处理）。</div>`
            : `<div style="display:flex;flex-direction:column;gap:0.35rem;max-block-size:150px;overflow-y:auto;">
                ${store.hoSources
                  .map(
                    (src) => `
                      <div style="display:flex;align-items:center;justify-content:space-between;gap:0.4rem;padding:0.35rem 0.5rem;border:1px solid var(--border-subtle);border-radius:var(--radius-sm);font-size:0.76rem;background:var(--surface-subtle);">
                        <div style="min-inline-size:0;flex:1;">
                          <div style="font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="${esc(src.f3EnglishTitle || src.sourceName)}">
                            ${esc(src.e3ChineseTitle || src.sourceName)}
                          </div>
                          <div class="field-hint" style="font-size:0.71rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
                            ${esc(src.f3EnglishTitle || src.sheetName)} · ${esc(src.h1Text || `${src.rows.length}行`)}
                          </div>
                        </div>
                        <button type="button" class="seg-option" data-ho-del-src="${esc(src.id)}" title="移除该剧本" style="padding:0.15rem 0.35rem;">${icons.close}</button>
                      </div>
                    `,
                  )
                  .join("")}
              </div>`
        }
      </div>

      <div class="rail-section">
        <div class="field-label-row">
          <h2 class="section-heading" style="margin:0;">② 目标语系与送翻模版（已选 ${store.hoSelectedLangs.length}）</h2>
          <div style="display:flex;gap:0.25rem;">
            <button type="button" id="btn-ho-lang-clear" class="btn btn-compact" style="font-size:0.72rem;padding:0.15rem 0.4rem;">全不选</button>
          </div>
        </div>
        <div class="col-grid-2" style="gap:0.4rem;">
          <div class="field-group">
            <label class="field-label" for="input-ho-date">命名日期 (YYYYMMDD)</label>
            <input
              id="input-ho-date"
              type="text"
              class="text-input mono-input"
              maxlength="8"
              value="${esc(store.hoDateYmd)}"
              placeholder="20261219"
            />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-ho-lang-search">筛选语种 / 前缀</label>
            <input
              id="input-ho-lang-search"
              type="search"
              class="text-input"
              value="${esc(store.hoLangSearch)}"
              placeholder="如 乌 / UA / 法..."
            />
          </div>
        </div>

        <div style="display:flex;flex-direction:column;gap:0.28rem;max-block-size:240px;overflow-y:auto;border:1px solid var(--border-subtle);border-radius:var(--radius-sm);padding:0.35rem;">
          ${visibleLangs
            .map((l) => {
              const r = resolvePunctuationRule(l, store.customRules);
              const checked = store.hoSelectedLangs.includes(l);
              const ov = store.quickLangOverrides[r.langName] || store.quickLangOverrides[l];
              const cl = store.cloudConfig?.linksByLang?.[r.langName] || store.cloudConfig?.linksByLang?.[l];
              const prefix =
                ov?.handoffLangPrefix?.trim() ||
                cl?.handoffLangPrefix?.trim() ||
                resolveDefaultHandoffPrefix(l);
              const localTpl = store.hoLocalTemplatesByLang[l];
              const cloudTplUrl = ov?.handoffTemplateUrl?.trim() || cl?.handoffTemplateUrl?.trim() || "";
              const tplBadge = localTpl
                ? `本地模版`
                : cloudTplUrl
                  ? `云端模版`
                  : `标准模版`;
              const tplInputId = `file-ho-tpl-${r.langCode}`;
              return `
                <div style="display:flex;align-items:center;justify-content:space-between;gap:0.35rem;padding:0.25rem 0.35rem;border-radius:var(--radius-sm);background:${checked ? "var(--surface-subtle)" : "transparent"};font-size:0.78rem;">
                  <label style="display:flex;align-items:center;gap:0.4rem;cursor:pointer;min-inline-size:0;flex:1;">
                    <input type="checkbox" data-ho-lang="${esc(l)}" ${checked ? "checked" : ""} />
                    <span style="font-weight:${checked ? "600" : "400"};white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(l)}</span>
                    <code style="font-size:0.7rem;color:var(--text-secondary);">${esc(prefix)}</code>
                  </label>
                  <div style="display:flex;align-items:center;gap:0.2rem;flex-shrink:0;">
                    <label
                      for="${esc(tplInputId)}"
                      class="btn btn-compact"
                      style="font-size:0.69rem;padding:0.1rem 0.35rem;"
                      title="${localTpl ? `已上传本地模版: ${esc(localTpl.fileName)}（点击更换）` : cloudTplUrl ? "已配置云端送翻模版（点击可临时上传本地 .xlsx 覆盖）" : "未配自定义模版时使用内置标准送翻模版（点击可上传该语系送翻模版 .xlsx）"}"
                    >${esc(tplBadge)}</label>
                    <input id="${esc(tplInputId)}" type="file" accept=".xlsx" data-ho-tpl-file="${esc(l)}" hidden />
                    ${
                      localTpl
                        ? `<button type="button" class="seg-option" data-ho-clear-tpl="${esc(l)}" title="移除本地模版" style="padding:0.05rem 0.25rem;font-size:0.7rem;">×</button>`
                        : ""
                    }
                  </div>
                </div>
              `;
            })
            .join("")}
        </div>
        <div class="field-hint" style="font-size:0.73rem;">
          自动跳过 <code>No need to translate</code> 行，仅提取需翻译行中的局部蓝字（俗语/撒但毒素/神话/经文/诗歌）及特殊代讲字幕，保留原英文提示换行追加到 <code>H</code> 列。
        </div>
      </div>
    `;
  }

  const logEntries = diagLog.getEntries().slice(-30);

  const isLockedToEnInTu =
    store.activeTab === "trilingual-update" &&
    (store.tuColumnScope === "zh_en" || store.tuColumnScope === "en_only");

  const isHandoffTab = store.activeTab === "handoff-extract";
  const ctaLabel = isHandoffTab
    ? `开始批量摘内容（${store.hoSources.length} 篇 × ${store.hoSelectedLangs.length} 语系）`
    : "开始执行整理（每次实时拉取云端）";

  container.innerHTML = `
    <aside class="setup-rail">
      ${
        isHandoffTab
          ? ""
          : `
      <div class="rail-section">
        <div class="field-label-row">
          <label class="field-label" for="select-target-lang">${isLockedToEnInTu ? "资料库语种（中英模式）" : "目标语种"}</label>
          <span class="field-hint">引号 ${esc(rule.doubleOpen)}…${esc(rule.doubleClose)}</span>
        </div>
        <select id="select-target-lang" class="select-input" ${isLockedToEnInTu ? "disabled" : ""}>
          ${langs
            .map(
              (l) =>
                `<option value="${esc(l)}" ${l === store.targetLanguage ? "selected" : ""}>${esc(l)}</option>`,
            )
            .join("")}
        </select>
        <div class="field-hint" style="font-size:0.75rem;">
          导出字体：${esc(typo.fontFamily)}（标题 ${typo.titleHalfPt / 2}pt / 正文 ${typo.bodyHalfPt / 2}pt / 摘自 ${typo.citationHalfPt / 2}pt）
        </div>
        <div style="display:flex;align-items:center;justify-content:space-between;gap:0.5rem;">
          <span class="field-hint">${
            catalogLoaded
              ? "云端单篇/摘自/圣经库已就绪"
              : hasCloudSource
                ? "已填链接，执行时自动拉取语种库"
                : "离线模式（可在右上角「设置」逐项填链接）"
          }</span>
          <button
            type="button"
            id="btn-load-lang-catalog"
            class="btn"
            ${!hasCloudSource || store.busy ? "disabled" : ""}
          >${icons.cloudSync} 同步语料</button>
        </div>
        <div class="field-hint" style="font-size:0.75rem;display:flex;align-items:center;gap:0.35rem;">
          ${icons.sparkle}
          <span>${
            store.geminiSummary.count > 0 && store.geminiEnabled
              ? `Gemini AI 精准摘取已启用 (${esc(store.geminiModel)} · ${store.geminiSummary.count} Key)`
              : "未配 Gemini AI Key（右上角「设置」添加后可按句精准摘取单篇局部神话）"
          }</span>
        </div>
      </div>
          `
      }

      ${tabSpecificHtml}

      <div class="rail-cta-footer">
        ${
          store.busy
            ? `
              <div class="rail-progress-wrap" role="progressbar" aria-valuenow="${store.progressPercent}" aria-valuemin="0" aria-valuemax="100" aria-label="整理处理进度">
                <div class="rail-progress-head">
                  <span class="rail-progress-label">${esc(store.progressLabel || "正在实时拉取云端数据...")}</span>
                  <span class="rail-progress-pct">${store.progressPercent}%</span>
                </div>
                <div class="rail-progress-track">
                  <div class="rail-progress-fill" style="inline-size:${store.progressPercent}%;"></div>
                </div>
              </div>
            `
            : ""
        }
        <button
          type="button"
          id="btn-run-workflow"
          class="btn btn-primary btn-block"
          ${store.busy ? "disabled" : ""}
        >${icons.play} ${store.busy ? `正在处理 (${store.progressPercent}%)...` : esc(ctaLabel)}</button>
      </div>

      <section class="live-log-panel" aria-label="运行日志">
        <div class="field-label-row" style="padding:0.35rem 0;">
          <span class="field-label">运行日志</span>
          <span class="field-hint">${logEntries.length} 条</span>
        </div>
        <div class="live-log-stream" style="max-block-size:150px;overflow-y:auto;">
          ${
            logEntries.length === 0
              ? `<div class="live-log-empty">选择样本文件或链接后点击「开始执行整理」。</div>`
              : logEntries
                  .map(
                    (e) =>
                      `<div class="live-log-item"><span class="live-log-lvl live-log-lvl-${e.level.toLowerCase()}">[${esc(e.level)}]</span> ${esc(e.message)}</div>`,
                  )
                  .join("")
          }
        </div>
      </section>
    </aside>
  `;

  // Bind common controls
  container.querySelector<HTMLSelectElement>("#select-target-lang")?.addEventListener("change", (e) => {
    callbacks.onChangeLanguage((e.target as HTMLSelectElement).value);
  });
  container.querySelector<HTMLButtonElement>("#btn-load-lang-catalog")?.addEventListener("click", () => {
    callbacks.onLoadCloudCatalog();
  });
  container.querySelector<HTMLButtonElement>("#btn-run-workflow")?.addEventListener("click", () => {
    callbacks.onRunActiveWorkflow();
  });

  // Bind script uploads & URL fetches
  (["s2a", "tu", "report", "ytb"] as const).forEach((prefix) => {
    container.querySelector<HTMLInputElement>(`#file-${prefix}-script`)?.addEventListener("change", (e) => {
      const f = (e.target as HTMLInputElement).files?.[0];
      if (f) callbacks.onUploadScriptFile(prefix, f);
    });
    container.querySelector<HTMLButtonElement>(`#btn-fetch-${prefix}-script`)?.addEventListener("click", () => {
      const inp = container.querySelector<HTMLInputElement>(`#url-${prefix}-script`);
      if (inp) callbacks.onFetchScriptUrl(prefix, inp.value.trim());
    });
    container.querySelector<HTMLSelectElement>(`#sheet-${prefix}-select`)?.addEventListener("change", (e) => {
      callbacks.onChangeScriptSheet(prefix, (e.target as HTMLSelectElement).value);
    });
  });

  // Bind DOCX uploads
  const docxSlots: Array<[string, "s2aTemplate" | "tuOld" | "tuBase" | "reportDocx" | "esDocx"]> = [
    ["#file-s2a-docx", "s2aTemplate"],
    ["#file-tu-old-docx", "tuOld"],
    ["#file-tu-base-docx", "tuBase"],
    ["#file-report-docx", "reportDocx"],
    ["#file-es-docx", "esDocx"],
  ];
  for (const [sel, key] of docxSlots) {
    container.querySelector<HTMLInputElement>(sel)?.addEventListener("change", (e) => {
      const f = (e.target as HTMLInputElement).files?.[0];
      if (f) callbacks.onUploadDocxFile(key, f);
    });
  }

  // Bind mode switchers
  container.querySelectorAll<HTMLButtonElement>("[data-tu-scope]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeTuColumnScope(btn.dataset.tuScope as TrilingualUpdateColumnScope);
    });
  });
  container.querySelectorAll<HTMLButtonElement>("[data-tu-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeTuMode(btn.dataset.tuMode as TrilingualUpdateMode);
    });
  });
  container.querySelectorAll<HTMLButtonElement>("[data-report-kind]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeReportKind(btn.dataset.reportKind as ReportKind);
    });
  });
  container.querySelectorAll<HTMLButtonElement>("[data-host-gender]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeHostGender(btn.dataset.hostGender as "female" | "male" | "auto");
    });
  });
  container.querySelectorAll<HTMLButtonElement>("[data-proxy-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeProxyMode(btn.dataset.proxyMode as ProxyVoiceMode);
    });
  });
  container.querySelector<HTMLInputElement>("#chk-drop-english")?.addEventListener("change", (e) => {
    callbacks.onToggleDropEnglish((e.target as HTMLInputElement).checked);
  });
  container.querySelectorAll<HTMLButtonElement>("[data-es-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      callbacks.onChangeEsMode(btn.dataset.esMode as ExtractScriptureMode);
    });
  });

  // Bind Tab 5: 送翻摘内容 controls
  container.querySelector<HTMLInputElement>("#file-ho-sources")?.addEventListener("change", (e) => {
    const files = (e.target as HTMLInputElement).files;
    if (files && files.length > 0) callbacks.onUploadHandoffSources(files);
  });
  container.querySelector<HTMLButtonElement>("#btn-ho-fetch-urls")?.addEventListener("click", () => {
    const ta = container.querySelector<HTMLTextAreaElement>("#url-ho-sources");
    if (ta) callbacks.onFetchHandoffSourceUrls(ta.value);
  });
  container.querySelector<HTMLButtonElement>("#btn-ho-clear-sources")?.addEventListener("click", () => {
    callbacks.onClearHandoffSources();
  });
  container.querySelectorAll<HTMLButtonElement>("[data-ho-del-src]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const id = btn.dataset.hoDelSrc;
      if (id) callbacks.onRemoveHandoffSource(id);
    });
  });
  container.querySelectorAll<HTMLInputElement>("[data-ho-lang]").forEach((chk) => {
    chk.addEventListener("change", () => {
      const lang = chk.dataset.hoLang;
      if (lang) callbacks.onToggleHandoffLang(lang, chk.checked);
    });
  });
  container.querySelector<HTMLButtonElement>("#btn-ho-lang-clear")?.addEventListener("click", () => {
    callbacks.onSetAllHandoffLangs(false);
  });
  container.querySelector<HTMLInputElement>("#input-ho-lang-search")?.addEventListener("input", (e) => {
    callbacks.onChangeHandoffLangSearch((e.target as HTMLInputElement).value);
  });
  container.querySelector<HTMLInputElement>("#input-ho-date")?.addEventListener("change", (e) => {
    callbacks.onChangeHandoffDate((e.target as HTMLInputElement).value.trim());
  });
  container.querySelectorAll<HTMLInputElement>("[data-ho-tpl-file]").forEach((inp) => {
    inp.addEventListener("change", () => {
      const lang = inp.dataset.hoTplFile;
      const f = inp.files?.[0];
      if (lang && f) callbacks.onUploadHandoffTemplate(lang, f);
    });
  });
  container.querySelectorAll<HTMLButtonElement>("[data-ho-clear-tpl]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const lang = btn.dataset.hoClearTpl;
      if (lang) callbacks.onClearHandoffTemplate(lang);
    });
  });
}
