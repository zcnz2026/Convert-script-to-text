import type http from "node:http";

export interface WorkbenchServerOptions {
  openBrowser?: boolean;
  isDev?: boolean;
  onRequestQuit?: () => void;
  nativeDialogs?: {
    pickDocxFiles?: (opts?: { title?: string; defaultDir?: string }) => Promise<string[]>;
    pickFolder?: (opts?: { title?: string; defaultDir?: string }) => Promise<string>;
    openLocalPath?: (targetPath: string) => Promise<{ ok: boolean }>;
  };
}

export function startWorkbenchServer(
  opts?: WorkbenchServerOptions,
): Promise<{ server: http.Server; port: number; url: string }>;
