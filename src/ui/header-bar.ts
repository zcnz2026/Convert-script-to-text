import { APP_VERSION } from "../platform/version";
import type { WorkflowId } from "../workflows/types";
import { icons } from "./icons";
import { store } from "./state";

function esc(s: string): string {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const TABS: Array<{ id: WorkflowId; label: string; icon: string }> = [
  { id: "script-to-article", label: "1. 剧转文", icon: icons.columns },
  { id: "trilingual-update", label: "2. 三语/中英更新", icon: icons.cloudSync },
  { id: "report-to-article", label: "3. 报道转文", icon: icons.subtitles },
  { id: "extract-scripture", label: "4. 摘神话/圣经", icon: icons.quotes },
  { id: "handoff-extract", label: "5. 送翻摘内容", icon: icons.tableGrid },
  { id: "part-merge", label: "6. 分part稿合并/拆分", icon: icons.partMerge },
];

export function renderHeaderBar(
  container: HTMLElement,
  actions: {
    onSwitchTab: (tab: WorkflowId) => void;
    onOpenSettings: () => void;
    onCheckUpdate: () => void;
  },
): void {
  const oauthConnected = store.auth.authorized;
  const oauthDotClass = oauthConnected
    ? "status-dot-ok"
    : store.auth.hasClientJson
      ? "status-dot-warn"
      : "status-dot-muted";
  const cloudDotClass = store.cloudConfig ? "status-dot-ok" : "status-dot-muted";

  const hasUpdate = Boolean(store.updateInfo?.hasUpdate);
  const currentVer = store.updateInfo?.currentVersion || APP_VERSION;
  const updateBtnLabel = store.updateChecking
    ? "正在检查..."
    : hasUpdate
      ? `发现新版本 v${store.updateInfo!.latestVersion}`
      : store.updateStatusText || "检查更新";

  const settingsTooltip = [
    oauthConnected
      ? `Google 已授权 (${store.auth.email || "已连接"})`
      : "Google OAuth 未授权",
    store.cloudConfig ? "云端总配置表已加载" : "云端总配置表未加载（支持本地离线模式）",
    "点击配置 OAuth JSON、总表链接、主持人对照表与标点规则",
  ].join(" · ");

  container.innerHTML = `
    <header class="topbar">
      <div class="brand-group">
        <img src="/app-icon.svg" alt="" class="brand-logo" width="24" height="24" />
        <h1 class="brand-title">剧本整理工作台</h1>
        <span class="version-link">v${esc(currentVer)}</span>
      </div>

      <div class="tablist-scroller main-tablist" role="tablist" aria-label="剧本整理功能切换">
        ${TABS.map((t) => {
          const active = store.activeTab === t.id;
          return `
            <button
              type="button"
              role="tab"
              class="tab-btn main-tab-btn"
              data-tab-id="${t.id}"
              aria-selected="${active}"
            >
              ${t.icon}
              <span>${esc(t.label)}</span>
            </button>
          `;
        }).join("")}
      </div>

      <div class="topbar-actions">
        <button
          type="button"
          id="btn-check-update"
          class="btn btn-update-check ${hasUpdate ? "btn-update-ready" : ""}"
          ${store.updateChecking || store.updateInstalling ? "disabled" : ""}
          title="${hasUpdate ? `检测到新版本 v${esc(store.updateInfo!.latestVersion)}，点击打开更新提醒栏一键升级` : "从 GitHub 检查是否有新版本发布"}"
        >
          ${icons.cloudSync}
          <span>${esc(updateBtnLabel)}</span>
        </button>

        <button
          type="button"
          id="btn-open-settings"
          class="btn btn-settings-trigger"
          title="${esc(settingsTooltip)}"
        >
          ${icons.settings}
          <span>设置与云端库</span>
          <span class="settings-dots" aria-hidden="true">
            <span class="status-dot ${oauthDotClass}"></span>
            <span class="status-dot ${cloudDotClass}"></span>
          </span>
        </button>
      </div>
    </header>
  `;

  container.querySelectorAll<HTMLButtonElement>("[data-tab-id]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const id = btn.dataset.tabId as WorkflowId;
      if (id) actions.onSwitchTab(id);
    });
  });

  container.querySelector<HTMLButtonElement>("#btn-check-update")?.addEventListener("click", () => {
    actions.onCheckUpdate();
  });

  container.querySelector<HTMLButtonElement>("#btn-open-settings")?.addEventListener("click", () => {
    actions.onOpenSettings();
  });
}
