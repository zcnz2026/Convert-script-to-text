import { SUPPORTED_GEMINI_MODELS } from "../ai/excerpt-extractor";
import { buildConfigTemplateXlsx } from "../catalog/config-template";
import { resolveDefaultHandoffPrefix } from "../catalog/handoff-presets";
import { parseSpeakerPresetsCsv } from "../catalog/host-gender-presets";
import { BUILTIN_PUNCTUATION_RULES, resolvePunctuationRule } from "../catalog/lang-presets";
import { buildEnglishCatalogFromHtmlData } from "../catalog/local-en-html-library";
import {
  getLanguageTypographySpec,
  parseSpecialPointsXlsx,
  resolveSpecialRuleProfile,
} from "../catalog/special-rules";
import { hostBridge } from "../platform/bridge";
import { diagLog } from "../platform/diag-log";
import { icons } from "./icons";
import { notifyStateChanged, savePrefsToStorage, store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function triggerDownload(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

type SettingsTabId = "cloud" | "guide" | "lang" | "report";

const TEMPLATE_GUIDE_ROWS: Array<[string, string, string]> = [
  [
    "1. 摘自汇总（含单篇链接列）",
    "模板「1_资料表链接」B 列",
    "点开《摘自汇总》子表复制地址栏带 #gid= 的链接。读取：单篇 Google 文档链接（如越语 I 列）、破折号版（L 列）、from 字幕版（M 列）、括号版（N 列）、诗歌摘自（O 列）、卷四精简版（R/S 列）。",
  ],
  [
    "2. 特殊摘自（含引导词）",
    "模板「1_资料表链接」C 列",
    "点开《特殊摘自》子表复制带 #gid= 的链接。读取：「文章用」括号摘自、「朗诵」破折号摘自、《跟随羔羊唱新歌・歌名》模板，以及底部第 45~55 行「全能神说：」「神说：」「主耶稣说：」等引导词。",
  ],
  [
    "3. 基督教圣经",
    "模板「1_资料表链接」D 列",
    "点开《基督教圣经》子表复制带 #gid= 的链接。自动识别章节列（C）、中文经文（D）、英文经文（E）、外文经文（F）与备注列（G）。",
  ],
  [
    "4. 神话诗歌目录",
    "模板「1_资料表链接」E 列",
    "点开《神话诗歌》子表复制带 #gid= 的链接。读取中文/英文/外文定稿歌名（自动去掉题号前缀）及可选单首云端链接（F 列）。",
  ],
  [
    "5. 教会诗歌目录",
    "模板「1_资料表链接」F 列",
    "点开《教会诗歌》子表复制带 #gid= 的链接。读取中文/英文/外文定稿歌名（D/E/F 列）及可选云端链接（K 列 / D1 总链接）。",
  ],
  [
    "6~10. 选填子表（俗语/圣经网/天主教/数字/零散片段）",
    "模板「1_资料表链接」G ~ K 列",
    "按需选填：G 列俗语表（两张表可用英文分号 ; 隔开）、H 列圣经网备选、I 列天主教圣经、J 列数字字母表、K 列零散片段/神的交通文档。",
  ],
  [
    "11~12. 送翻摘内容配置（语系前缀 / 送翻模版）",
    "模板「1_资料表链接」L ~ M 列",
    "选填：L 列送翻语系前缀（如 EN-UA、EN-VN，留空自动按内置语种代码带出），M 列该语系对应的「送翻模版」Google 表格链接（供「5. 送翻摘内容」自动复制合并并生成文件）。",
  ],
  [
    "第 2 页「2_表内列位置定位」",
    "表头规范时无需改；列位特殊时按示例填字母",
    "模板内已直接印好「越南语」5 张子表的真实列字母示例（摘自汇总 I/L/N/M/R/S/O、圣经 C/D/E/F/G、神话诗歌 B/C/D/F、教会诗歌 D/E/F/K）。某语种列位不同时照抄一行改字母即可。",
  ],
];

let activeSettingsTab: SettingsTabId = "cloud";

export function openSettingsDialog(
  dialog: HTMLDialogElement,
  actions: {
    onLoadCloudConfig: (url: string) => Promise<void>;
    onLoadTaskMaster: (url: string) => Promise<void>;
    onLoadReportMaster: (url: string) => Promise<void>;
    onSyncCurrentLang: () => Promise<void>;
  },
): void {
  const render = (notice = "") => {
    const rule = resolvePunctuationRule(store.targetLanguage, store.customRules);
    const typo = getLanguageTypographySpec(rule.langCode);
    const special = resolveSpecialRuleProfile(rule.langCode, store.specialProfiles);
    const qOv = store.quickLangOverrides[rule.langName] ?? {};
    const qCols = qOv.cols ?? {};
    const digitsPreview = rule.nonArabicDigits
      ? Object.entries(rule.nonArabicDigits)
          .map(([k, v]) => `${k}→${v}`)
          .join(" ")
      : "标准阿拉伯数字 (0-9)";

    const oauthBadgeCls = store.auth.authorized
      ? "pill-ok"
      : store.auth.hasClientJson
        ? "pill-warn"
        : "pill-muted";
    const oauthBadgeText = store.auth.authorized
      ? `已授权 · ${store.auth.email || "Google 账号"}`
      : store.auth.hasClientJson
        ? `待点击登录 (${store.auth.clientIdMasked})`
        : "未上传 OAuth JSON";

    const cloudTabHtml = `
      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">
            ${icons.shieldCheck}
            <span>第 1 步：Google OAuth 2.0 账号授权（读取云端表格与单篇 .docx 必选）</span>
          </div>
          <span class="settings-status-pill ${oauthBadgeCls}">${esc(oauthBadgeText)}</span>
        </div>
        <div class="field-hint">上传桌面端 Google OAuth 客户端 <code>.json</code> 凭据并登录拥有云端资料表查看权限的账号（本地离线对齐剧本可跳过）。</div>
        <div class="btn-row-compact">
          <label class="btn" for="file-oauth-json">上传 OAuth .json</label>
          <input id="file-oauth-json" type="file" accept=".json,application/json" hidden />
          <button type="button" id="btn-oauth-login" class="btn btn-primary" ${!store.auth.hasClientJson ? "disabled" : ""}>
            ${store.auth.authorized ? "重新授权登录" : "登录 Google 账号"}
          </button>
          <button type="button" id="btn-oauth-logout" class="btn" ${!store.auth.authorized ? "disabled" : ""}>退出登录</button>
        </div>
      </div>

      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">
            ${icons.key}
            <span>第 2 步：Gemini AI 精准摘取密钥（解决单篇长段中只引用几句时的首尾精准对齐）</span>
          </div>
          <span class="settings-status-pill ${store.geminiSummary.count > 0 && store.geminiEnabled ? "pill-ok" : "pill-warn"}">
            ${store.geminiSummary.count > 0 ? (store.geminiEnabled ? `已启用 · ${store.geminiSummary.count} 个密钥` : "已暂停") : "未添加 API Key"}
          </span>
        </div>
        <label style="display:flex;align-items:center;gap:0.45rem;font-size:var(--text-sm);cursor:pointer;">
          <input type="checkbox" id="chk-gemini-enable" ${store.geminiEnabled ? "checked" : ""} />
          <span>启用 Gemini AI 辅助精准摘取单篇神的话（强制 100% 逐字核验单篇原文子串，绝不改字或自由重译）</span>
        </label>
        <div class="col-grid-2">
          <div class="field-group">
            <label class="field-label" for="sel-gemini-model">选用 Gemini 模型</label>
            <select id="sel-gemini-model" class="select-input">
              ${SUPPORTED_GEMINI_MODELS.map(
                (m) => `<option value="${esc(m.id)}" ${store.geminiModel === m.id ? "selected" : ""}>${esc(m.label)}</option>`,
              ).join("")}
            </select>
          </div>
          <div class="field-group">
            <label class="field-label" for="sel-gemini-rotation">多密钥轮换方式</label>
            <select id="sel-gemini-rotation" class="select-input">
              <option value="round_robin" ${store.geminiRotation === "round_robin" ? "selected" : ""}>均衡轮换 + 报错自动秒切</option>
              <option value="failover" ${store.geminiRotation === "failover" ? "selected" : ""}>主备顺序切换</option>
            </select>
          </div>
        </div>
        ${
          store.geminiSummary.maskedKeys.length > 0
            ? `<div style="display:flex;flex-wrap:wrap;gap:0.4rem;">
                ${store.geminiSummary.maskedKeys
                  .map(
                    (mk, idx) => `
                      <span class="settings-status-pill pill-muted" style="gap:0.35rem;">
                        <code>#${idx + 1} ${esc(mk)}</code>
                        <button type="button" class="seg-option" data-del-gemini-idx="${idx}" style="padding:0 0.25rem;font-size:0.72rem;">删除</button>
                      </span>
                    `,
                  )
                  .join("")}
              </div>`
            : ""
        }
        <div class="url-action-row">
          <input
            type="password"
            id="input-gemini-keys"
            class="text-input mono-input"
            placeholder="粘贴 Gemini API Key（AIza...，支持用分号或逗号一次粘贴多个追加）..."
          />
          <button type="button" id="btn-add-gemini-keys" class="btn btn-primary">保存密钥</button>
          <button type="button" id="btn-test-gemini-keys" class="btn" ${store.geminiSummary.count === 0 ? "disabled" : ""}>测速验活</button>
        </div>
        <div id="gemini-test-results" class="field-hint"></div>
      </div>

      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">
            ${icons.folderOpen}
            <span>本地英文《话在肉身显现》最新稿 HTML 文件夹（解决英文无 Google 单篇稿问题）</span>
          </div>
          <span class="settings-status-pill ${store.localEnHtmlDir ? "pill-ok" : "pill-muted"}">
            ${store.localEnHtmlDir ? (store.enHtmlArticleCount > 0 ? `已索引 ${store.enHtmlArticleCount} 篇` : "已指定路径") : "可选配置"}
          </span>
        </div>
        <div class="field-hint">英文没有云端单篇 Google 文档，选择本地存放《话在肉身显现》卷一～卷七 <code>.html / .htm</code> 汇总稿的文件夹后，中英更新、三语同步中英列及英文摘神话将直接从本地最新 HTML 库精准查摘并自动清除 <code>(s)/(pl)</code> 标记。</div>
        <div class="url-action-row">
          <input
            type="text"
            id="input-local-en-html-dir"
            class="text-input mono-input"
            placeholder="选择或粘贴本地《话在肉身显现》最新稿 HTML 文件夹路径..."
            value="${esc(store.localEnHtmlDir)}"
          />
          <button type="button" id="btn-pick-en-html-dir" class="btn">浏览文件夹</button>
          <button type="button" id="btn-index-en-html-dir" class="btn btn-primary">测试并索引</button>
        </div>
      </div>

      <div class="method-card method-card-recommended">
        <div class="method-card-head">
          <div class="method-card-title">
            <span>当前语种「${esc(rule.langName)}」各子表链接</span>
            ${qOv.articleCatalogUrl || qOv.bibleSheetUrl ? `<span class="settings-status-pill pill-ok">已配置</span>` : `<span class="settings-status-pill pill-info">点开对应子表复制地址栏 #gid= 链接粘贴</span>`}
          </div>
        </div>
        <div class="col-grid-2">
          <div class="field-group">
            <label class="field-label" for="input-q-catalog-url">1. 摘自汇总（含单篇 Google 文档链接列）</label>
            <input type="text" id="input-q-catalog-url" class="text-input" placeholder="粘贴《摘自汇总》子表链接 (#gid=...)" value="${esc(qOv.articleCatalogUrl ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-q-special-url">2. 特殊摘自（含“全能神说”等引导词）</label>
            <input type="text" id="input-q-special-url" class="text-input" placeholder="粘贴《特殊摘自》子表链接 (#gid=...)" value="${esc(qOv.specialCitationsUrl ?? "")}" />
          </div>
        </div>
        <div class="col-grid-3">
          <div class="field-group">
            <label class="field-label" for="input-q-bible-url">3. 基督教圣经</label>
            <input type="text" id="input-q-bible-url" class="text-input" placeholder="粘贴《基督教圣经》子表链接 (#gid=...)" value="${esc(qOv.bibleSheetUrl ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-q-word-hymn-url">4. 神话诗歌目录</label>
            <input type="text" id="input-q-word-hymn-url" class="text-input" placeholder="粘贴《神话诗歌》子表链接 (#gid=...)" value="${esc(qOv.wordHymnDirUrl ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-q-church-hymn-url">5. 教会诗歌目录</label>
            <input type="text" id="input-q-church-hymn-url" class="text-input" placeholder="粘贴《教会诗歌》子表链接 (#gid=...)" value="${esc(qOv.churchHymnDirUrl ?? "")}" />
          </div>
        </div>
        <details class="compact-details">
          <summary style="font-size:var(--text-sm);color:var(--text-secondary);">展开选填项（6. 俗语表 / 7~10. 备选库 / 11~12. 送翻语系前缀与送翻模版）</summary>
          <div class="compact-details-body" style="padding-top:0.5rem;gap:0.55rem;">
            <div class="col-grid-2">
              <div class="field-group">
                <label class="field-label" for="input-q-idiom-url">6. 俗语/撒但毒素表（两张表用 ; 隔开）</label>
                <input type="text" id="input-q-idiom-url" class="text-input" placeholder="选填：俗语子表链接" value="${esc(qOv.idiomSheetUrl ?? "")}" />
              </div>
              <div class="field-group">
                <label class="field-label" for="input-q-fellow-url">10. 零散片段 / 神的交通 Word</label>
                <input type="text" id="input-q-fellow-url" class="text-input" placeholder="选填：Google Docs 链接" value="${esc(qOv.fellowshipDocUrl ?? "")}" />
              </div>
            </div>
            <div class="col-grid-3">
              <div class="field-group">
                <label class="field-label" for="input-q-online-bible-url">7. 圣经网备选</label>
                <input type="text" id="input-q-online-bible-url" class="text-input" placeholder="选填 (#gid=...)" value="${esc(qOv.onlineBibleBackupUrl ?? "")}" />
              </div>
              <div class="field-group">
                <label class="field-label" for="input-q-catholic-url">8. 天主教圣经</label>
                <input type="text" id="input-q-catholic-url" class="text-input" placeholder="选填 (#gid=...)" value="${esc(qOv.catholicBibleUrl ?? "")}" />
              </div>
              <div class="field-group">
                <label class="field-label" for="input-q-digits-url">9. 数字、字母表</label>
                <input type="text" id="input-q-digits-url" class="text-input" placeholder="选填 (#gid=...)" value="${esc(qOv.digitsSheetUrl ?? "")}" />
              </div>
            </div>
            <div class="col-grid-2">
              <div class="field-group">
                <label class="field-label" for="input-q-handoff-prefix">11. 送翻语系前缀（如 EN-UA）</label>
                <input type="text" id="input-q-handoff-prefix" class="text-input mono-input" placeholder="默认 ${esc(resolveDefaultHandoffPrefix(rule.langName))}" value="${esc(qOv.handoffLangPrefix ?? "")}" />
              </div>
              <div class="field-group">
                <label class="field-label" for="input-q-handoff-tpl-url">12. 送翻模版 Google 表格链接（选填）</label>
                <input type="text" id="input-q-handoff-tpl-url" class="text-input" placeholder="选填：粘贴该语系送翻模版 Google 表格链接" value="${esc(qOv.handoffTemplateUrl ?? "")}" />
              </div>
            </div>
          </div>
        </details>
        <div class="btn-row-compact">
          <button type="button" id="btn-save-quick-override" class="btn btn-primary">保存并立即同步「${esc(rule.langName)}」</button>
          <button type="button" id="btn-clear-quick-override" class="btn">清空当前语种链接</button>
        </div>
      </div>

      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">
            <span>方式二（多语种批量管理）：用「云端配置表」Excel 模板逐项填多语种</span>
            <span class="settings-status-pill ${store.cloudConfig ? "pill-ok" : "pill-muted"}">
              ${store.cloudConfig ? `已连接 (${Object.keys(store.cloudConfig.linksByLang).length} 语种)` : "含 B~K 列逐项示例"}
            </span>
          </div>
          <button type="button" id="btn-download-config-template" class="btn btn-compact">${icons.download} 下载逐项配置模板 (.xlsx)</button>
        </div>
        <div class="field-hint">模板里已把 <code>1.摘自汇总</code> ～ <code>10.零散片段</code> 拆成独立的 B～K 列，并附带越南语列位示例；上传到 Google 表格填好后粘贴链接：</div>
        <div class="url-action-row">
          <input
            type="text"
            id="input-cloud-config-url"
            class="text-input"
            placeholder="粘贴填好的「云端配置表」Google Sheets 链接..."
            value="${esc(store.cloudConfigUrl)}"
          />
          <button type="button" id="btn-load-cloud-config" class="btn btn-primary">连接配置表</button>
        </div>
      </div>

      <div class="method-card">
        <details class="compact-details">
          <summary style="font-size:var(--text-sm);color:var(--text-secondary);">可选：报道转文专用《报道类主持人/导语/代讲声明表》链接</summary>
          <div class="compact-details-body" style="padding-top:0.5rem;gap:0.5rem;">
            <div class="url-action-row">
              <input
                type="text"
                id="input-report-master-url"
                class="text-input"
                placeholder="做「3. 报道转文」时可粘贴主持人/代讲声明 Google Sheets 链接..."
                value="${esc(store.reportFilterMasterUrl)}"
              />
              <button type="button" id="btn-load-report-master" class="btn">同步报道用词</button>
            </div>
          </div>
        </details>
      </div>
    `;

    const guideTabHtml = `
      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">
            ${icons.folderOpen}
            <span>本地英文《话在肉身显现》最新稿 HTML 文件夹（解决英文无 Google 单篇稿问题）</span>
          </div>
          <span class="settings-status-pill ${store.localEnHtmlDir ? "pill-ok" : "pill-muted"}">
            ${store.localEnHtmlDir ? (store.enHtmlArticleCount > 0 ? `已索引 ${store.enHtmlArticleCount} 篇` : "已指定路径") : "可选配置"}
          </span>
        </div>
        <div class="field-hint">英文没有云端单篇 Google 文档，选择本地存放《话在肉身显现》卷一～卷七 <code>.html / .htm</code> 汇总稿的文件夹后，中英更新、三语同步中英列及英文摘神话将直接从本地最新 HTML 库精准查摘并自动清除 <code>(s)/(pl)</code> 标记。</div>
        <div class="url-action-row">
          <input
            type="text"
            id="input-local-en-html-dir"
            class="text-input mono-input"
            placeholder="选择或粘贴本地《话在肉身显现》最新稿 HTML 文件夹路径..."
            value="${esc(store.localEnHtmlDir)}"
          />
          <button type="button" id="btn-pick-en-html-dir" class="btn">浏览文件夹</button>
          <button type="button" id="btn-index-en-html-dir" class="btn btn-primary">测试并索引</button>
        </div>
      </div>

      <div class="method-card method-card-recommended">
        <div class="method-card-head">
          <div class="method-card-title">「云端总配置表」模板 3 步使用法</div>
          <button type="button" id="btn-guide-dl-template" class="btn btn-primary btn-compact">${icons.download} 下载标准配置表模板 (.xlsx)</button>
        </div>
        <div class="field-hint" style="line-height:1.65;">
          1. 点击右上角下载 <code>剧本转文章_云端总配置模板.xlsx</code>，上传到你们的 Google 云端硬盘，<strong>右键 → 打开方式 → Google 表格</strong>（在浏览器顶部若看到绿标 <code>.XLSX</code>，点「文件 → 另存为 Google 表格」拿到标准在线链接）。<br/>
          2. 打开第 1 个工作表 <strong><code>1_资料表链接</code></strong>：既可以直接在最上面两行填 <code>《任务表格》</code> 和 <code>《2026报道类剧本筛选列》</code> 链接，也可以在下方对应语种行填各语种的 <code>《XX语整理书籍相关资料》</code> 链接。<br/>
          3. 第 2 个工作表 <strong><code>2_表内列位置定位</code></strong> 与第 3 个工作表 <strong><code>3_标点规则</code></strong> <strong>平时完全不用改</strong>（工作台会自动识别越语 <code>I/L/M/N/O/R/S</code>、英语 <code>F~L/P/Q</code> 等表头列位，也内置了 36 语种标点与官方字体）；只有某语种表格无表头或列位极特殊时才需在 <code>2_表内列位置定位</code> 加一行覆盖。
        </div>
      </div>

      <div class="spec-table-wrap">
        <table class="spec-table">
          <thead>
            <tr>
              <th style="inline-size:190px;">你们现有的表格/文档</th>
              <th style="inline-size:230px;">填在模板哪个位置</th>
              <th>程序自动读取的内容与规则</th>
            </tr>
          </thead>
          <tbody>
            ${TEMPLATE_GUIDE_ROWS.map(
              ([name, where, desc]) => `
                <tr>
                  <td style="font-weight:600;color:var(--text-primary);">${esc(name)}</td>
                  <td class="field-hint" style="color:var(--text-primary);">${esc(where)}</td>
                  <td class="field-hint" style="line-height:1.55;">${esc(desc)}</td>
                </tr>
              `,
            ).join("")}
          </tbody>
        </table>
      </div>
    `;

    const langTabHtml = `
      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">当前目标语种排版与特殊规则预览：${esc(rule.langName)}</div>
          <label class="btn btn-compact" for="file-special-points-xlsx">导入 ★各语种特殊点.xlsx</label>
          <input id="file-special-points-xlsx" type="file" accept=".xlsx" hidden />
        </div>
        <div class="field-hint" style="line-height:1.7;">
          官方导出字体：<strong>${esc(typo.fontFamily)}</strong> ·
          字号：标题 <strong>${typo.titleHalfPt / 2}pt</strong> / 正文 <strong>${typo.bodyHalfPt / 2}pt</strong> / 摘自与作者 <strong>${typo.citationHalfPt / 2}pt</strong><br/>
          双引号：<code>${esc(rule.doubleOpen)} … ${esc(rule.doubleClose)}</code> ·
          单引号：<code>${esc(rule.singleOpen || "无")} … ${esc(rule.singleClose || "无")}</code> ·
          省略号：<code>${esc(rule.ellipsis)}</code> ·
          句点位置：<code>${esc(rule.periodMode)}</code><br/>
          独立摘自去括号：<strong>${rule.standaloneCitationStripParens ? "是" : "否"}</strong> ·
          圣经来源批注：<strong>${special.bibleSourceCommentRequired ? "必填" : "按兜底"}</strong> ·
          耶和华神名批注：<strong>${special.jehovahNameCommentRequired ? "提醒" : "否"}</strong> ·
          数字格式：<code>${esc(digitsPreview)}</code>
          ${special.rawNotes ? `<br/>★特殊注意点：${esc(special.rawNotes)}` : ""}
        </div>
        <div class="field-hint">当前已加载 ${store.specialProfiles.length} 个语种特殊点档案与 ${BUILTIN_PUNCTUATION_RULES.length} 个语种标点规范。</div>
      </div>

      <div class="method-card">
        <div class="method-card-title">「${esc(rule.langName)}」《摘自汇总》列位手动微调（默认留空 = 自动按表头识别）</div>
        <div class="field-hint">仅当该语种《整理书籍相关资料》表头特殊、自动识别未命中时填写列字母（例如越南语：单篇 <code>I</code>、破折号 <code>L</code>、括号 <code>N</code>、from版 <code>M</code>、卷四破折号 <code>R</code>、卷四括号 <code>S</code>）。</div>
        <div class="col-grid-3">
          <div class="field-group">
            <label class="field-label" for="input-col-link">单篇链接列 (如 I)</label>
            <input type="text" id="input-col-link" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogDocLinkCol ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-col-dash">破折号摘自列 (如 L)</label>
            <input type="text" id="input-col-dash" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogTargetCiteCol ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-col-brk">括号摘自列 (如 N)</label>
            <input type="text" id="input-col-brk" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogTargetBracketCiteCol ?? "")}" />
          </div>
        </div>
        <div class="col-grid-3">
          <div class="field-group">
            <label class="field-label" for="input-col-from">from 版列 (如 M)</label>
            <input type="text" id="input-col-from" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogTargetSubtitleBandCiteCol ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-col-v4d">卷四破折号 (如 R)</label>
            <input type="text" id="input-col-v4d" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogTargetVol4ShortCiteCol ?? "")}" />
          </div>
          <div class="field-group">
            <label class="field-label" for="input-col-v4b">卷四括号 (如 S)</label>
            <input type="text" id="input-col-v4b" class="text-input mono-input" placeholder="自动识别" value="${esc(qCols.catalogTargetVol4ShortBracketCiteCol ?? "")}" />
          </div>
        </div>
        <div class="btn-row-compact">
          <button type="button" id="btn-save-lang-cols" class="btn btn-primary">保存「${esc(rule.langName)}」列位并重新同步</button>
        </div>
      </div>
    `;

    const reportTabHtml = `
      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">界面外观主题</div>
          <div class="segmented-group" role="group" aria-label="界面外观主题">
            <button type="button" class="seg-option" data-theme="system" aria-pressed="${store.themeMode === "system"}">跟随系统</button>
            <button type="button" class="seg-option" data-theme="light" aria-pressed="${store.themeMode === "light"}">浅色</button>
            <button type="button" class="seg-option" data-theme="dark" aria-pressed="${store.themeMode === "dark"}">深色</button>
          </div>
        </div>
      </div>

      <div class="method-card">
        <div class="method-card-head">
          <div class="method-card-title">报道类主持人（男/女）、导语/结语与代讲声明对照表</div>
          <label class="btn btn-compact" for="file-speaker-csv">导入对照表 CSV</label>
          <input id="file-speaker-csv" type="file" accept=".csv,.txt" hidden />
        </div>
        <div class="field-hint">可在「云端连接与账号」页粘贴《2026报道类剧本筛选列》在线同步，也可在此离线导入 CSV。</div>
        <div class="spec-table-wrap" style="max-block-size:260px;overflow-y:auto;">
          <table class="spec-table">
            <thead>
              <tr>
                <th>语种</th>
                <th>女主播</th>
                <th>男主播</th>
                <th>导语 / 结语</th>
                <th>代讲声明（女/男/多）</th>
              </tr>
            </thead>
            <tbody>
              ${store.speakerPresets
                .map(
                  (p) => `
                    <tr>
                      <td class="mono-cell">${esc(p.langCode)}</td>
                      <td>${esc(p.hostFemale)}</td>
                      <td>${esc(p.hostMale)}</td>
                      <td>${esc([p.introHeading, p.closingHeading].filter(Boolean).join(" / ") || "-")}</td>
                      <td>${esc(p.proxyStatementFemale ? "已配置 3 档" : "-")}</td>
                    </tr>
                  `,
                )
                .join("")}
            </tbody>
          </table>
        </div>
      </div>
    `;

    const bodyHtml =
      activeSettingsTab === "cloud"
        ? cloudTabHtml
        : activeSettingsTab === "guide"
          ? guideTabHtml
          : activeSettingsTab === "lang"
            ? langTabHtml
            : reportTabHtml;

    dialog.innerHTML = `
      <div class="dialog-header">
        <h1 id="dlg-settings-title" class="dialog-title">设置与云端资料库配置</h1>
        <button type="button" class="seg-option" data-close-settings aria-label="关闭设置窗口">${icons.close}</button>
      </div>
      <div class="dialog-tabs-bar" role="tablist" aria-label="设置分类">
        <button type="button" role="tab" class="tab-btn" data-st-tab="cloud" aria-selected="${activeSettingsTab === "cloud"}">1. 云端连接与账号</button>
        <button type="button" role="tab" class="tab-btn" data-st-tab="guide" aria-selected="${activeSettingsTab === "guide"}">2. 模板与表格用法说明</button>
        <button type="button" role="tab" class="tab-btn" data-st-tab="lang" aria-selected="${activeSettingsTab === "lang"}">3. 语种列位与特殊点 (${esc(rule.langName)})</button>
        <button type="button" role="tab" class="tab-btn" data-st-tab="report" aria-selected="${activeSettingsTab === "report"}">4. 报道用词与外观</button>
      </div>
      <div class="dialog-body" role="tabpanel">
        ${notice ? `<div class="notice-bar notice-info" style="border-radius:var(--radius-sm);">${esc(notice)}</div>` : ""}
        ${bodyHtml}
      </div>
      <div class="dialog-footer">
        <button type="button" id="btn-settings-done" class="btn btn-primary" autofocus>保存并完成</button>
      </div>
    `;

    dialog.querySelectorAll<HTMLElement>("[data-close-settings]").forEach((btn) => {
      btn.addEventListener("click", () => dialog.close());
    });

    dialog.querySelectorAll<HTMLButtonElement>("[data-st-tab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        activeSettingsTab = (btn.dataset.stTab as SettingsTabId) || "cloud";
        render();
      });
    });

    const handleDownloadTemplate = () => {
      const bytes = buildConfigTemplateXlsx(store.cloudConfig ?? undefined);
      triggerDownload(
        bytes,
        "剧本转文章_云端总配置模板.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    };
    dialog.querySelector("#btn-download-config-template")?.addEventListener("click", handleDownloadTemplate);
    dialog.querySelector("#btn-guide-dl-template")?.addEventListener("click", handleDownloadTemplate);

    dialog.querySelector<HTMLButtonElement>("#btn-pick-en-html-dir")?.addEventListener("click", async () => {
      try {
        const picked = await hostBridge.pickLocalFolder({
          title: "选择英文《话在肉身显现》最新稿 HTML 文件夹",
          defaultDir: store.localEnHtmlDir || undefined,
        });
        if (!picked) return;
        store.localEnHtmlDir = picked;
        store.enHtmlCatalog = null;
        store.enHtmlLoadedDir = "";
        savePrefsToStorage();
        const inp = dialog.querySelector<HTMLInputElement>("#input-local-en-html-dir");
        if (inp) inp.value = picked;
        const payload = await hostBridge.loadLocalEnHtmlLibrary(picked);
        store.enHtmlCatalog = buildEnglishCatalogFromHtmlData(payload);
        store.enHtmlLoadedDir = picked;
        store.enHtmlArticleCount = payload.articles.length;
        diagLog.info("英文HTML库", `已索引本地《话在肉身显现》最新稿：${payload.fileNames.length} 个文件，共 ${payload.articles.length} 篇`);
        notifyStateChanged();
        render(`已成功索引本地英文《话在肉身显现》最新稿：共 ${payload.fileNames.length} 个 HTML 文件、${payload.articles.length} 篇！`);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelector<HTMLButtonElement>("#btn-index-en-html-dir")?.addEventListener("click", async () => {
      const dirVal = dialog.querySelector<HTMLInputElement>("#input-local-en-html-dir")?.value.trim() ?? "";
      store.localEnHtmlDir = dirVal;
      store.enHtmlCatalog = null;
      store.enHtmlLoadedDir = "";
      store.enHtmlArticleCount = 0;
      savePrefsToStorage();
      if (!dirVal) {
        notifyStateChanged();
        render("已清空本地英文 HTML 文件夹路径。");
        return;
      }
      try {
        const payload = await hostBridge.loadLocalEnHtmlLibrary(dirVal);
        store.enHtmlCatalog = buildEnglishCatalogFromHtmlData(payload);
        store.enHtmlLoadedDir = dirVal;
        store.enHtmlArticleCount = payload.articles.length;
        diagLog.info("英文HTML库", `已索引本地《话在肉身显现》最新稿：${payload.fileNames.length} 个文件，共 ${payload.articles.length} 篇`);
        notifyStateChanged();
        render(`已成功索引本地英文《话在肉身显现》最新稿：共 ${payload.fileNames.length} 个 HTML 文件、${payload.articles.length} 篇！`);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelector<HTMLInputElement>("#file-oauth-json")?.addEventListener("change", async (e) => {
      const f = (e.target as HTMLInputElement).files?.[0];
      if (!f) return;
      try {
        const rawJson = await f.text();
        store.auth = await hostBridge.saveOAuthClientJson(rawJson);
        diagLog.info("OAuth", "已保存桌面端 OAuth JSON 凭据");
        notifyStateChanged();
        render("已保存 OAuth JSON 凭据，请点击「登录 Google 账号」完成浏览器授权。");
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelector<HTMLButtonElement>("#btn-oauth-login")?.addEventListener("click", async () => {
      try {
        store.auth = await hostBridge.startOAuthLogin();
        diagLog.info("OAuth", `Google 账号登录成功：${store.auth.email}`);
        notifyStateChanged();
        render(`Google 账号已授权：${store.auth.email}`);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelector<HTMLButtonElement>("#btn-oauth-logout")?.addEventListener("click", async () => {
      store.auth = await hostBridge.logoutOAuth();
      diagLog.info("OAuth", "已退出 Google 账号授权");
      notifyStateChanged();
      render("已退出 Google 账号授权。");
    });

    dialog.querySelector<HTMLButtonElement>("#btn-load-cloud-config")?.addEventListener("click", async () => {
      const url = dialog.querySelector<HTMLInputElement>("#input-cloud-config-url")?.value.trim() ?? "";
      if (!url) return;
      store.cloudConfigUrl = url;
      savePrefsToStorage();
      await actions.onLoadCloudConfig(url);
      render("云端总配置表已连接成功！");
    });

    dialog.querySelector<HTMLInputElement>("#chk-gemini-enable")?.addEventListener("change", (e) => {
      store.geminiEnabled = (e.target as HTMLInputElement).checked;
      savePrefsToStorage();
      notifyStateChanged();
      render();
    });

    dialog.querySelector<HTMLSelectElement>("#sel-gemini-model")?.addEventListener("change", (e) => {
      store.geminiModel = (e.target as HTMLSelectElement).value || "gemini-3.8-flash";
      savePrefsToStorage();
      notifyStateChanged();
    });

    dialog.querySelector<HTMLSelectElement>("#sel-gemini-rotation")?.addEventListener("change", (e) => {
      store.geminiRotation = ((e.target as HTMLSelectElement).value as "round_robin" | "failover") || "round_robin";
      savePrefsToStorage();
    });

    dialog.querySelector<HTMLButtonElement>("#btn-add-gemini-keys")?.addEventListener("click", async () => {
      const raw = dialog.querySelector<HTMLInputElement>("#input-gemini-keys")?.value.trim() ?? "";
      if (!raw) return;
      try {
        store.geminiSummary = await hostBridge.saveGeminiKeys(raw, true);
        store.geminiEnabled = true;
        savePrefsToStorage();
        notifyStateChanged();
        render(`已保存 Gemini API 密钥（当前共 ${store.geminiSummary.count} 个密钥）！`);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelectorAll<HTMLButtonElement>("[data-del-gemini-idx]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const idx = Number(btn.dataset.delGeminiIdx);
        try {
          store.geminiSummary = await hostBridge.deleteGeminiKey(idx);
          notifyStateChanged();
          render(`已移除第 #${idx + 1} 个密钥。`);
        } catch (err) {
          alert(err instanceof Error ? err.message : String(err));
        }
      });
    });

    dialog.querySelector<HTMLButtonElement>("#btn-test-gemini-keys")?.addEventListener("click", async () => {
      const box = dialog.querySelector<HTMLElement>("#gemini-test-results");
      if (box) box.textContent = `正在测试 ${store.geminiSummary.count} 个密钥 (${store.geminiModel})...`;
      try {
        const reports = await hostBridge.testGeminiKeys(store.geminiModel);
        if (box) {
          box.innerHTML = reports
            .map(
              (r) =>
                `<div style="color:${r.ok ? "var(--status-ok-fg)" : "var(--status-err-fg)"};">#${r.index + 1} ${esc(r.maskedKey)}: ${esc(r.detail)}</div>`,
            )
            .join("");
        }
      } catch (err) {
        if (box) box.textContent = `测试失败: ${err instanceof Error ? err.message : String(err)}`;
      }
    });

    const persistOpenTabInputsIfPresent = async (): Promise<boolean> => {
      let needSyncLang = false;

      const enHtmlInp = dialog.querySelector<HTMLInputElement>("#input-local-en-html-dir");
      if (enHtmlInp && enHtmlInp.value.trim() !== store.localEnHtmlDir) {
        store.localEnHtmlDir = enHtmlInp.value.trim();
        store.enHtmlCatalog = null;
        store.enHtmlLoadedDir = "";
        store.enHtmlArticleCount = 0;
        savePrefsToStorage();
      }

      const geminiKeyInp = dialog.querySelector<HTMLInputElement>("#input-gemini-keys");
      if (geminiKeyInp && geminiKeyInp.value.trim().length >= 16) {
        store.geminiSummary = await hostBridge.saveGeminiKeys(geminiKeyInp.value.trim(), true);
        store.geminiEnabled = true;
        savePrefsToStorage();
        notifyStateChanged();
      }
      const cfgInput = dialog.querySelector<HTMLInputElement>("#input-cloud-config-url");
      if (cfgInput) {
        const cfgUrl = cfgInput.value.trim();
        if (cfgUrl && (cfgUrl !== store.cloudConfigUrl || !store.cloudConfig)) {
          store.cloudConfigUrl = cfgUrl;
          savePrefsToStorage();
          await actions.onLoadCloudConfig(cfgUrl);
          return true;
        }
      }

      const qCatInput = dialog.querySelector<HTMLInputElement>("#input-q-catalog-url");
      if (qCatInput) {
        const val = (sel: string) => dialog.querySelector<HTMLInputElement>(sel)?.value.trim() ?? "";
        const prev = store.quickLangOverrides[rule.langName] ?? {};
        const nextOv = {
          ...prev,
          articleCatalogUrl: val("#input-q-catalog-url") || undefined,
          specialCitationsUrl: val("#input-q-special-url") || undefined,
          bibleSheetUrl: val("#input-q-bible-url") || undefined,
          wordHymnDirUrl: val("#input-q-word-hymn-url") || undefined,
          churchHymnDirUrl: val("#input-q-church-hymn-url") || undefined,
          idiomSheetUrl: val("#input-q-idiom-url") || undefined,
          onlineBibleBackupUrl: val("#input-q-online-bible-url") || undefined,
          catholicBibleUrl: val("#input-q-catholic-url") || undefined,
          digitsSheetUrl: val("#input-q-digits-url") || undefined,
          fellowshipDocUrl: val("#input-q-fellow-url") || undefined,
          handoffLangPrefix: val("#input-q-handoff-prefix") || undefined,
          handoffTemplateUrl: val("#input-q-handoff-tpl-url") || undefined,
        };
        if (JSON.stringify(nextOv) !== JSON.stringify(prev)) {
          store.quickLangOverrides[rule.langName] = nextOv;
          delete store.catalogsByLang[rule.langName];
          savePrefsToStorage();
          needSyncLang = true;
        } else if (!store.catalogsByLang[rule.langName] && (nextOv.articleCatalogUrl || nextOv.bibleSheetUrl)) {
          needSyncLang = true;
        }
      }

      const colLinkInput = dialog.querySelector<HTMLInputElement>("#input-col-link");
      if (colLinkInput) {
        const val = (sel: string) => (dialog.querySelector<HTMLInputElement>(sel)?.value.trim() ?? "").toUpperCase();
        const prev = store.quickLangOverrides[rule.langName] ?? {};
        const nextCols = {
          ...(prev.cols ?? {}),
          catalogDocLinkCol: val("#input-col-link"),
          catalogTargetCiteCol: val("#input-col-dash"),
          catalogTargetBracketCiteCol: val("#input-col-brk"),
          catalogTargetSubtitleBandCiteCol: val("#input-col-from"),
          catalogTargetVol4ShortCiteCol: val("#input-col-v4d"),
          catalogTargetVol4ShortBracketCiteCol: val("#input-col-v4b"),
        };
        if (JSON.stringify(nextCols) !== JSON.stringify(prev.cols ?? {})) {
          store.quickLangOverrides[rule.langName] = { ...prev, cols: nextCols };
          delete store.catalogsByLang[rule.langName];
          savePrefsToStorage();
          needSyncLang = true;
        }
      }

      if (needSyncLang && store.auth.authorized) {
        await actions.onSyncCurrentLang();
        return true;
      }
      return false;
    };

    dialog.querySelector<HTMLButtonElement>("#btn-settings-done")?.addEventListener("click", async () => {
      try {
        await persistOpenTabInputsIfPresent();
      } finally {
        dialog.close();
      }
    });

    dialog.querySelector<HTMLButtonElement>("#btn-load-report-master")?.addEventListener("click", async () => {
      const url = dialog.querySelector<HTMLInputElement>("#input-report-master-url")?.value.trim() ?? "";
      if (!url) return;
      store.reportFilterMasterUrl = url;
      savePrefsToStorage();
      await actions.onLoadReportMaster(url);
      render("《2026报道类剧本筛选列》已同步成功！");
    });

    dialog.querySelector<HTMLButtonElement>("#btn-save-quick-override")?.addEventListener("click", async () => {
      const val = (sel: string) => dialog.querySelector<HTMLInputElement>(sel)?.value.trim() ?? "";
      const prev = store.quickLangOverrides[rule.langName] ?? {};
      store.quickLangOverrides[rule.langName] = {
        ...prev,
        articleCatalogUrl: val("#input-q-catalog-url") || undefined,
        specialCitationsUrl: val("#input-q-special-url") || undefined,
        bibleSheetUrl: val("#input-q-bible-url") || undefined,
        wordHymnDirUrl: val("#input-q-word-hymn-url") || undefined,
        churchHymnDirUrl: val("#input-q-church-hymn-url") || undefined,
        idiomSheetUrl: val("#input-q-idiom-url") || undefined,
        onlineBibleBackupUrl: val("#input-q-online-bible-url") || undefined,
        catholicBibleUrl: val("#input-q-catholic-url") || undefined,
        digitsSheetUrl: val("#input-q-digits-url") || undefined,
        fellowshipDocUrl: val("#input-q-fellow-url") || undefined,
        handoffLangPrefix: val("#input-q-handoff-prefix") || undefined,
        handoffTemplateUrl: val("#input-q-handoff-tpl-url") || undefined,
      };
      savePrefsToStorage();
      await actions.onSyncCurrentLang();
      render(`已保存并同步「${rule.langName}」各子表语料！`);
    });

    dialog.querySelector<HTMLButtonElement>("#btn-clear-quick-override")?.addEventListener("click", () => {
      delete store.quickLangOverrides[rule.langName];
      savePrefsToStorage();
      diagLog.info("临时覆盖", `已清除「${rule.langName}」单语临时覆盖配置`);
      notifyStateChanged();
      render(`已清除「${rule.langName}」临时覆盖配置。`);
    });

    dialog.querySelector<HTMLButtonElement>("#btn-save-lang-cols")?.addEventListener("click", async () => {
      const val = (sel: string) => (dialog.querySelector<HTMLInputElement>(sel)?.value.trim() ?? "").toUpperCase();
      const prev = store.quickLangOverrides[rule.langName] ?? {};
      store.quickLangOverrides[rule.langName] = {
        ...prev,
        cols: {
          ...(prev.cols ?? {}),
          catalogDocLinkCol: val("#input-col-link"),
          catalogTargetCiteCol: val("#input-col-dash"),
          catalogTargetBracketCiteCol: val("#input-col-brk"),
          catalogTargetSubtitleBandCiteCol: val("#input-col-from"),
          catalogTargetVol4ShortCiteCol: val("#input-col-v4d"),
          catalogTargetVol4ShortBracketCiteCol: val("#input-col-v4b"),
        },
      };
      savePrefsToStorage();
      await actions.onSyncCurrentLang();
      render(`已保存「${rule.langName}」列位设置！`);
    });

    dialog.querySelector<HTMLInputElement>("#file-special-points-xlsx")?.addEventListener("change", async (e) => {
      const f = (e.target as HTMLInputElement).files?.[0];
      if (!f) return;
      try {
        const bytes = new Uint8Array(await f.arrayBuffer());
        const profiles = await parseSpecialPointsXlsx(bytes);
        if (profiles.length === 0) {
          alert("未在 Excel 中识别到语种特殊点行");
          return;
        }
        store.specialProfiles = profiles;
        savePrefsToStorage();
        diagLog.info("特殊点规则", `已从 ${f.name} 导入 ${profiles.length} 个语种特殊点规则`);
        notifyStateChanged();
        render(`已导入 ${profiles.length} 个语种特殊点规则。`);
      } catch (err) {
        alert(err instanceof Error ? err.message : String(err));
      }
    });

    dialog.querySelector<HTMLInputElement>("#file-speaker-csv")?.addEventListener("change", async (e) => {
      const f = (e.target as HTMLInputElement).files?.[0];
      if (!f) return;
      const text = await f.text();
      const parsed = parseSpeakerPresetsCsv(text);
      if (parsed.length === 0) {
        alert("未识别到有效的主持人对照表行（格式：语种,女主播前缀,男主播前缀,说明标签）");
        return;
      }
      store.speakerPresets = parsed;
      savePrefsToStorage();
      diagLog.info("主持人对照表", `已导入 ${parsed.length} 个语种的男女主播前缀映射`);
      render(`已导入 ${parsed.length} 个语种的主持人对照表。`);
    });

    dialog.querySelectorAll<HTMLButtonElement>("[data-theme]").forEach((btn) => {
      btn.addEventListener("click", () => {
        store.themeMode = btn.dataset.theme as typeof store.themeMode;
        document.documentElement.style.colorScheme =
          store.themeMode === "system" ? "light dark" : store.themeMode;
        savePrefsToStorage();
        render();
      });
    });
  };

  render();
  if (!dialog.open) dialog.showModal();
}
