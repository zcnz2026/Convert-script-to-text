export function getAppCurrentVersion(): string;
export function compareSemver(a: string, b: string): number;
export function detectRuntimeUpdateMode(): string;
export function getUpdateProgress(): {
  phase: string;
  percent: number;
  downloadedBytes: number;
  totalBytes: number;
  message: string;
  error: string;
};
export function checkGithubUpdate(opts?: { force?: boolean }): Promise<unknown>;
export function performOneClickUpdate(opts?: { onRequestQuit?: () => void }): Promise<unknown>;
