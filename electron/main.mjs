import path from "node:path";
import { fileURLToPath } from "node:url";
import { app, BrowserWindow, dialog, shell } from "electron";
import { startWorkbenchServer } from "../server/main.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

let mainWindow = null;
let httpServer = null;
let serverLaunchUrl = "";

async function createMainWindow(url) {
  mainWindow = new BrowserWindow({
    width: 1420,
    height: 880,
    minWidth: 1024,
    minHeight: 680,
    title: `剧本转文章 v${app.getVersion()}`,
    autoHideMenuBar: true,
    backgroundColor: "#f8fafc",
    icon: path.resolve(__dirname, "..", "build", "icon.png"),
    webPreferences: {
      preload: path.resolve(__dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  mainWindow.webContents.setWindowOpenHandler(({ url: targetUrl }) => {
    if (/^https?:\/\//i.test(targetUrl) && !targetUrl.startsWith("http://127.0.0.1:")) {
      shell.openExternal(targetUrl);
      return { action: "deny" };
    }
    return { action: "allow" };
  });

  mainWindow.on("closed", () => {
    mainWindow = null;
  });

  await mainWindow.loadURL(url);
}

const gotTheLock = app.requestSingleInstanceLock();
if (!gotTheLock) {
  app.quit();
} else {
  app.on("second-instance", () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  app.whenReady().then(async () => {
    try {
      process.env.WORKBENCH_USER_DATA_DIR = app.getPath("userData");
      process.env.WORKBENCH_DIST_DIR = path.resolve(__dirname, "..", "dist");

      const { server, url } = await startWorkbenchServer({
        openBrowser: false,
        isDev: false,
        onRequestQuit: () => {
          if (httpServer) {
            try {
              httpServer.closeAllConnections?.();
              httpServer.close();
            } catch {
              // ignore
            }
            httpServer = null;
          }
          app.quit();
          setTimeout(() => {
            app.exit(0);
          }, 900).unref();
        },
        nativeDialogs: {
          pickDocxFiles: async ({ title, defaultDir } = {}) => {
            const opts = {
              title: title || "选择 Word 文档 (.docx)",
              ...(defaultDir ? { defaultPath: defaultDir } : {}),
              properties: ["openFile", "multiSelections"],
              filters: [{ name: "Word 文档 (*.docx)", extensions: ["docx"] }],
            };
            const res = mainWindow
              ? await dialog.showOpenDialog(mainWindow, opts)
              : await dialog.showOpenDialog(opts);
            return res.canceled ? [] : res.filePaths;
          },
          pickFolder: async ({ title, defaultDir } = {}) => {
            const opts = {
              title: title || "选择文件夹",
              ...(defaultDir ? { defaultPath: defaultDir } : {}),
              properties: ["openDirectory", "createDirectory"],
            };
            const res = mainWindow
              ? await dialog.showOpenDialog(mainWindow, opts)
              : await dialog.showOpenDialog(opts);
            return res.canceled || !res.filePaths[0] ? "" : res.filePaths[0];
          },
          pickAnyFiles: async ({ title, defaultDir, extensions } = {}) => {
            const exts = Array.isArray(extensions) && extensions.length > 0 ? extensions : ["docx", "xlsx", "csv"];
            const opts = {
              title: title || "选择文件",
              ...(defaultDir ? { defaultPath: defaultDir } : {}),
              properties: ["openFile", "multiSelections"],
              filters: [{ name: `支持的文件 (${exts.map((e) => `*.${e}`).join(", ")})`, extensions: exts }],
            };
            const res = mainWindow
              ? await dialog.showOpenDialog(mainWindow, opts)
              : await dialog.showOpenDialog(opts);
            return res.canceled ? [] : res.filePaths;
          },
          openLocalPath: async (targetPath, { revealInFolder = false } = {}) => {
            if (revealInFolder) {
              shell.showItemInFolder(targetPath);
              return { ok: true };
            }
            const errMsg = await shell.openPath(targetPath);
            if (errMsg) {
              throw new Error(errMsg);
            }
            return { ok: true };
          },
        },
      });
      httpServer = server;
      serverLaunchUrl = url;
      await createMainWindow(url);
    } catch (err) {
      dialog.showErrorBox(
        "剧本转文章启动失败",
        err instanceof Error ? err.stack || err.message : String(err),
      );
      app.quit();
    }
  });

  app.on("activate", () => {
    if (!mainWindow && serverLaunchUrl) {
      void createMainWindow(serverLaunchUrl);
    }
  });

  app.on("window-all-closed", () => {
    if (process.platform !== "darwin") {
      app.quit();
    }
  });

  app.on("before-quit", () => {
    if (httpServer) {
      try {
        httpServer.closeAllConnections?.();
        httpServer.close();
      } catch {
        // ignore
      }
      httpServer = null;
    }
  });
}
