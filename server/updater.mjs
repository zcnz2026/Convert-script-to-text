import { execFile, spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, "..");

export const GITHUB_REPO_OWNER = "zcnz2026";
export const GITHUB_REPO_NAME = "Convert-script-to-text";
const LATEST_RELEASE_API = `https://api.github.com/repos/${GITHUB_REPO_OWNER}/${GITHUB_REPO_NAME}/releases/latest`;
const RELEASES_PAGE_URL = `https://github.com/${GITHUB_REPO_OWNER}/${GITHUB_REPO_NAME}/releases/latest`;

let updateProgressState = {
  phase: "idle", // "idle" | "checking" | "downloading" | "installing" | "done" | "error"
  percent: 0,
  downloadedBytes: 0,
  totalBytes: 0,
  message: "",
  error: "",
};

let cachedReleaseInfo = null;
let cachedAtMs = 0;

export function getAppCurrentVersion() {
  try {
    const pkgPath = path.join(ROOT_DIR, "package.json");
    const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf8"));
    return String(pkg.version || "0.0.1").trim();
  } catch {
    return "0.0.1";
  }
}

export function compareSemver(a, b) {
  const clean = (v) =>
    String(v || "")
      .trim()
      .replace(/^v/i, "")
      .split("-")[0]
      .split(".")
      .map((n) => Number.parseInt(n, 10) || 0);
  const pa = clean(a);
  const pb = clean(b);
  const len = Math.max(pa.length, pb.length, 3);
  for (let i = 0; i < len; i += 1) {
    const da = pa[i] ?? 0;
    const db = pb[i] ?? 0;
    if (da > db) return 1;
    if (da < db) return -1;
  }
  return 0;
}

export function detectRuntimeUpdateMode() {
  const isElectron = Boolean(process.versions && process.versions.electron);
  if (isElectron) {
    if (process.env.PORTABLE_EXECUTABLE_FILE) {
      return "electron-portable";
    }
    return process.platform === "darwin" ? "electron-mac" : "electron-nsis";
  }
  if (fs.existsSync(path.join(ROOT_DIR, ".git")) || fs.existsSync(path.join(ROOT_DIR, "..", ".git"))) {
    return "git-dev";
  }
  return "standalone";
}

function isAllowedGithubDownloadUrl(rawUrl) {
  try {
    const u = new URL(String(rawUrl || ""));
    if (u.protocol !== "https:") return false;
    const h = u.hostname.toLowerCase();
    return (
      h === "github.com" ||
      h.endsWith(".github.com") ||
      h === "objects.githubusercontent.com" ||
      h.endsWith(".githubusercontent.com")
    );
  } catch {
    return false;
  }
}

export function getUpdateProgress() {
  return { ...updateProgressState };
}

export async function checkGithubUpdate({ force = false } = {}) {
  const currentVersion = getAppCurrentVersion();
  const runtimeMode = detectRuntimeUpdateMode();

  if (!force && cachedReleaseInfo && Date.now() - cachedAtMs < 60_000) {
    return {
      ...cachedReleaseInfo,
      currentVersion,
      hasUpdate: compareSemver(cachedReleaseInfo.latestVersion, currentVersion) > 0,
      runtimeMode,
    };
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 12_000);
  try {
    const resp = await fetch(LATEST_RELEASE_API, {
      headers: {
        Accept: "application/vnd.github+json",
        "User-Agent": `ConvertScriptToText/${currentVersion}`,
      },
      signal: controller.signal,
    });

    if (resp.status === 404) {
      return {
        currentVersion,
        latestVersion: currentVersion,
        hasUpdate: false,
        releaseName: "",
        releaseNotes: "",
        publishedAt: "",
        htmlUrl: RELEASES_PAGE_URL,
        runtimeMode,
        assets: [],
      };
    }

    if (!resp.ok) {
      throw new Error(`检查 GitHub 版本失败 (HTTP ${resp.status})`);
    }

    const data = await resp.json();
    const tagName = String(data.tag_name || "").trim();
    const latestVersion = tagName.replace(/^v/i, "") || currentVersion;
    const rawAssets = Array.isArray(data.assets) ? data.assets : [];

    const assets = rawAssets
      .filter((a) => a && isAllowedGithubDownloadUrl(a.browser_download_url))
      .map((a) => ({
        name: String(a.name || ""),
        size: Number(a.size || 0),
        downloadUrl: String(a.browser_download_url || ""),
      }));

    const info = {
      currentVersion,
      latestVersion,
      hasUpdate: compareSemver(latestVersion, currentVersion) > 0,
      releaseName: String(data.name || tagName || `v${latestVersion}`),
      releaseNotes: String(data.body || "").trim(),
      publishedAt: String(data.published_at || ""),
      htmlUrl: String(data.html_url || RELEASES_PAGE_URL),
      runtimeMode,
      assets,
    };

    cachedReleaseInfo = info;
    cachedAtMs = Date.now();
    return info;
  } finally {
    clearTimeout(timer);
  }
}

async function downloadFileWithProgress(url, destPath, expectedSize = 0) {
  if (!isAllowedGithubDownloadUrl(url)) {
    throw new Error("不安全的更新下载链接来源");
  }

  updateProgressState = {
    phase: "downloading",
    percent: 1,
    downloadedBytes: 0,
    totalBytes: expectedSize,
    message: "正在连接 GitHub 下载新版本安装包...",
    error: "",
  };

  const resp = await fetch(url, {
    redirect: "follow",
    headers: {
      "User-Agent": `ConvertScriptToText/${getAppCurrentVersion()}`,
    },
  });

  if (!resp.ok || !resp.body) {
    throw new Error(`下载更新包失败 (HTTP ${resp.status})`);
  }

  const total = Number(resp.headers.get("content-length") || expectedSize || 0);
  updateProgressState.totalBytes = total;

  const tmpPath = `${destPath}.part`;
  const fileStream = fs.createWriteStream(tmpPath);
  let downloaded = 0;

  try {
    for await (const chunk of resp.body) {
      const buf = Buffer.from(chunk);
      downloaded += buf.length;
      if (!fileStream.write(buf)) {
        await new Promise((r) => fileStream.once("drain", r));
      }
      const pct = total > 0 ? Math.min(99, Math.max(1, Math.round((downloaded / total) * 100))) : 50;
      const mbDone = (downloaded / (1024 * 1024)).toFixed(1);
      const mbTotal = total > 0 ? (total / (1024 * 1024)).toFixed(1) : "?";
      updateProgressState = {
        phase: "downloading",
        percent: pct,
        downloadedBytes: downloaded,
        totalBytes: total,
        message: `正在下载更新包 ${pct}%（${mbDone} / ${mbTotal} MB）...`,
        error: "",
      };
    }

    await new Promise((resolve, reject) => {
      fileStream.end((err) => (err ? reject(err) : resolve()));
    });

    if (downloaded < 1024 * 200) {
      throw new Error("下载的更新包体积异常，已中止安装");
    }

    if (fs.existsSync(destPath)) {
      fs.unlinkSync(destPath);
    }
    fs.renameSync(tmpPath, destPath);
  } catch (err) {
    fileStream.destroy();
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore cleanup error
    }
    throw err;
  }
}

function spawnWindowsUpdateApplier({ mode, downloadedPath, targetExePath }) {
  if (mode !== "portable") {
    // Official electron-builder NSIS silent auto-update & auto-relaunch flags:
    //   --updated   : waits for exiting app mutex & reuses existing registry InstallLocation
    //   /S          : 100% silent background installation
    //   --force-run : automatically relaunches the updated app once extraction finishes
    // Spawning the GUI-subsystem NSIS Setup.exe directly avoids Windows PowerShell
    // `-WindowStyle Hidden` + `DETACHED_PROCESS` startup aborts and Defender script blocks.
    spawn(downloadedPath, ["--updated", "/S", "--force-run"], {
      detached: true,
      stdio: "ignore",
    }).unref();
    return;
  }

  // Portable single-file EXE mode: use -EncodedCommand without `-WindowStyle Hidden`
  // (`windowsHide: true` hides the console via CREATE_NO_WINDOW without triggering PowerShell's GetConsoleWindow() abort)
  const psScript = [
    "$ErrorActionPreference = 'SilentlyContinue'",
    "Start-Sleep -Milliseconds 1800",
    "for ($i = 0; $i -lt 20; $i++) {",
    "  Move-Item -LiteralPath $env:UPD_DOWNLOADED -Destination $env:UPD_TARGET -Force -ErrorAction SilentlyContinue",
    "  if ($?) { break }",
    "  Start-Sleep -Milliseconds 600",
    "}",
    "Start-Process -FilePath $env:UPD_TARGET",
  ].join("\r\n");
  const encoded = Buffer.from(psScript, "utf16le").toString("base64");

  spawn(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
    {
      detached: false,
      windowsHide: true,
      stdio: "ignore",
      env: {
        ...process.env,
        UPD_DOWNLOADED: downloadedPath,
        UPD_TARGET: targetExePath,
      },
    },
  ).unref();
}

export async function performOneClickUpdate({ onRequestQuit } = {}) {
  try {
    const info = await checkGithubUpdate({ force: true });
    if (!info.hasUpdate) {
      updateProgressState = {
        phase: "done",
        percent: 100,
        downloadedBytes: 0,
        totalBytes: 0,
        message: `当前已是最新版本 v${info.currentVersion}`,
        error: "",
      };
      return { action: "already-latest", version: info.currentVersion };
    }

    const mode = info.runtimeMode;

    // 1. Local Git repository mode: git pull + npm run build + reload page
    if (mode === "git-dev") {
      updateProgressState = {
        phase: "installing",
        percent: 35,
        downloadedBytes: 0,
        totalBytes: 0,
        message: "正在从 GitHub 拉取最新代码并重新编译前端资源...",
        error: "",
      };
      await execFileAsync("git", ["pull", "--ff-only", "origin", "main"], { cwd: ROOT_DIR });
      updateProgressState.percent = 75;
      const npmCmd = process.platform === "win32" ? "npm.cmd" : "npm";
      await execFileAsync(npmCmd, ["run", "build"], { cwd: ROOT_DIR });
      cachedReleaseInfo = null;
      updateProgressState = {
        phase: "done",
        percent: 100,
        downloadedBytes: 0,
        totalBytes: 0,
        message: `已更新至 v${info.latestVersion}，正在刷新页面...`,
        error: "",
      };
      return { action: "reload-page", version: info.latestVersion };
    }

    // 2. Windows Portable EXE mode
    if (mode === "electron-portable" && process.platform === "win32") {
      const portableAsset =
        info.assets.find((a) => /Portable.*\.exe$/i.test(a.name)) ||
        info.assets.find((a) => /\.exe$/i.test(a.name));
      if (!portableAsset) {
        return { action: "open-url", url: info.htmlUrl };
      }
      const targetExe = process.env.PORTABLE_EXECUTABLE_FILE;
      const destUpdateFile = `${targetExe}.new-${info.latestVersion}.exe`;
      await downloadFileWithProgress(portableAsset.downloadUrl, destUpdateFile, portableAsset.size);

      updateProgressState = {
        phase: "installing",
        percent: 100,
        downloadedBytes: portableAsset.size,
        totalBytes: portableAsset.size,
        message: `下载完成，正在自动替换并重启 v${info.latestVersion}...`,
        error: "",
      };

      spawnWindowsUpdateApplier({
        mode: "portable",
        downloadedPath: destUpdateFile,
        targetExePath: targetExe,
      });
      setTimeout(() => {
        if (onRequestQuit) onRequestQuit();
        else process.exit(0);
      }, 450);
      return { action: "restarting", version: info.latestVersion };
    }

    // 3. Windows NSIS Installed Desktop App (or standalone Windows fallback)
    if (process.platform === "win32") {
      const setupAsset =
        info.assets.find((a) => /Setup.*\.exe$/i.test(a.name)) ||
        info.assets.find((a) => /\.exe$/i.test(a.name));
      if (!setupAsset) {
        return { action: "open-url", url: info.htmlUrl };
      }
      const destInstaller = path.join(os.tmpdir(), setupAsset.name);
      await downloadFileWithProgress(setupAsset.downloadUrl, destInstaller, setupAsset.size);

      updateProgressState = {
        phase: "installing",
        percent: 100,
        downloadedBytes: setupAsset.size,
        totalBytes: setupAsset.size,
        message: `下载完成，正在自动安装 v${info.latestVersion} 并重启...`,
        error: "",
      };

      spawnWindowsUpdateApplier({
        mode: "nsis",
        downloadedPath: destInstaller,
        targetExePath: process.execPath,
      });
      setTimeout(() => {
        if (onRequestQuit) onRequestQuit();
        else process.exit(0);
      }, 450);
      return { action: "restarting", version: info.latestVersion };
    }

    // 4. macOS DMG / ZIP fallback
    const archKey = process.arch === "arm64" ? "arm64" : "x64";
    const macAsset =
      info.assets.find((a) => a.name.includes(archKey) && /\.dmg$/i.test(a.name)) ||
      info.assets.find((a) => /\.dmg$/i.test(a.name));
    if (macAsset) {
      const downloadsDir = path.join(os.homedir(), "Downloads");
      const destDmg = path.join(downloadsDir, macAsset.name);
      await downloadFileWithProgress(macAsset.downloadUrl, destDmg, macAsset.size);
      spawn("open", [destDmg], { detached: true, stdio: "ignore" }).unref();
      updateProgressState = {
        phase: "done",
        percent: 100,
        downloadedBytes: macAsset.size,
        totalBytes: macAsset.size,
        message: `已下载并打开 v${info.latestVersion} 安装镜像`,
        error: "",
      };
      return { action: "opened-installer", version: info.latestVersion };
    }

    return { action: "open-url", url: info.htmlUrl };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    updateProgressState = {
      phase: "error",
      percent: 0,
      downloadedBytes: 0,
      totalBytes: 0,
      message: "",
      error: msg,
    };
    throw err;
  }
}
