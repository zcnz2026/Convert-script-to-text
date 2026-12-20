const { contextBridge, webUtils } = require("electron");

contextBridge.exposeInMainWorld("workbenchFileBridge", {
  getPathForFile(file) {
    try {
      if (webUtils && typeof webUtils.getPathForFile === "function") {
        return webUtils.getPathForFile(file) || "";
      }
      return (file && file.path) || "";
    } catch {
      return "";
    }
  },
});
