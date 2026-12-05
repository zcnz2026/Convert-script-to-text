import type { OAuthSessionInfo } from "../types/config";

function getLocalSessionToken(): string {
  if (typeof window === "undefined") return "";
  const url = new URL(window.location.href);
  const fromQuery = url.searchParams.get("wb_token");
  if (fromQuery) {
    sessionStorage.setItem("wb_session_token", fromQuery);
    url.searchParams.delete("wb_token");
    window.history.replaceState({}, "", url.toString());
    return fromQuery;
  }
  return sessionStorage.getItem("wb_session_token") ?? "";
}

async function callHost<T>(command: string, payload: Record<string, unknown> = {}): Promise<T> {
  const token = getLocalSessionToken();
  const resp = await fetch(`/api/${command}`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "X-Workbench-Token": token,
    },
    body: JSON.stringify(payload),
  });
  const data = (await resp.json().catch(() => ({}))) as {
    ok?: boolean;
    result?: T;
    error?: string;
  };
  if (!resp.ok || data.ok === false) {
    throw new Error(data.error || `本地桥接调用失败 (${resp.status})`);
  }
  return data.result as T;
}

export interface AppUpdateInfo {
  currentVersion: string;
  latestVersion: string;
  hasUpdate: boolean;
  releaseName: string;
  releaseNotes: string;
  publishedAt: string;
  htmlUrl: string;
  runtimeMode: "electron-nsis" | "electron-portable" | "electron-mac" | "git-dev" | "standalone";
  assets: Array<{ name: string; size: number; downloadUrl: string }>;
}

export interface AppUpdateProgress {
  phase: "idle" | "checking" | "downloading" | "installing" | "done" | "error";
  percent: number;
  downloadedBytes: number;
  totalBytes: number;
  message: string;
  error: string;
}

export const hostBridge = {
  initSessionToken(): void {
    getLocalSessionToken();
  },

  checkAppUpdate(force = false): Promise<AppUpdateInfo> {
    return callHost<AppUpdateInfo>("check_update", { force });
  },

  getUpdateProgress(): Promise<AppUpdateProgress> {
    return callHost<AppUpdateProgress>("get_update_progress");
  },

  performAppUpdate(): Promise<{ action: string; version?: string; url?: string }> {
    return callHost<{ action: string; version?: string; url?: string }>("perform_update");
  },

  getAuthStatus(): Promise<OAuthSessionInfo> {
    return callHost<OAuthSessionInfo>("get_auth_status");
  },

  saveOAuthClientJson(rawJson: string): Promise<OAuthSessionInfo> {
    return callHost<OAuthSessionInfo>("save_oauth_client_json", { rawJson });
  },

  startOAuthLogin(): Promise<OAuthSessionInfo> {
    return callHost<OAuthSessionInfo>("start_oauth_login");
  },

  logoutOAuth(): Promise<OAuthSessionInfo> {
    return callHost<OAuthSessionInfo>("logout_oauth");
  },

  getValidAccessToken(): Promise<string> {
    return callHost<string>("get_valid_access_token");
  },

  getGeminiKeySummary(): Promise<{ count: number; maskedKeys: string[] }> {
    return callHost<{ count: number; maskedKeys: string[] }>("get_gemini_key_summary");
  },

  async saveGeminiKeys(
    rawKeysText: string,
    append = false,
  ): Promise<{ count: number; maskedKeys: string[] }> {
    if (append) {
      try {
        const existing = await callHost<string[]>("get_plain_gemini_keys");
        const incoming = rawKeysText
          .split(/[\r\n,;]+/)
          .map((k) => k.trim())
          .filter((k) => k.length >= 16);
        const merged = [...new Set([...existing, ...incoming])].join("\n");
        return await callHost<{ count: number; maskedKeys: string[] }>("save_gemini_keys", {
          rawKeysText: merged,
          append: false,
        });
      } catch {
        // fall through
      }
    }
    return callHost<{ count: number; maskedKeys: string[] }>("save_gemini_keys", {
      rawKeysText,
      append,
    });
  },

  async deleteGeminiKey(index: number): Promise<{ count: number; maskedKeys: string[] }> {
    try {
      return await callHost<{ count: number; maskedKeys: string[] }>("delete_gemini_key", { index });
    } catch (err) {
      if (err instanceof Error && /未知接口命令/.test(err.message)) {
        const existing = await callHost<string[]>("get_plain_gemini_keys");
        existing.splice(index, 1);
        return callHost<{ count: number; maskedKeys: string[] }>("save_gemini_keys", {
          rawKeysText: existing.join("\n"),
        });
      }
      throw err;
    }
  },

  async testGeminiKeys(
    model: string,
  ): Promise<Array<{ index: number; maskedKey: string; ok: boolean; latencyMs: number; detail: string }>> {
    try {
      return await callHost<
        Array<{ index: number; maskedKey: string; ok: boolean; latencyMs: number; detail: string }>
      >("test_gemini_keys", { model });
    } catch (err) {
      if (err instanceof Error && /未知接口命令/.test(err.message)) {
        const keys = await callHost<string[]>("get_plain_gemini_keys");
        const { GoogleGenAI } = await import("@google/genai");
        const out: Array<{ index: number; maskedKey: string; ok: boolean; latencyMs: number; detail: string }> = [];
        for (let i = 0; i < keys.length; i += 1) {
          const k = keys[i];
          const t0 = Date.now();
          const mk = k.length > 10 ? `${k.slice(0, 6)}...${k.slice(-4)}` : "***";
          try {
            const ai = new GoogleGenAI({ apiKey: k });
            await ai.interactions.create({
              model,
              input: "ping",
              response_format: {
                type: "text",
                mime_type: "application/json",
                schema: { type: "object", properties: { ok: { type: "boolean" } }, required: ["ok"] },
              },
              store: false,
            });
            const ms = Math.max(1, Date.now() - t0);
            out.push({ index: i, maskedKey: mk, ok: true, latencyMs: ms, detail: `可用 · ${model} (${ms}ms)` });
          } catch (e) {
            out.push({
              index: i,
              maskedKey: mk,
              ok: false,
              latencyMs: Math.max(1, Date.now() - t0),
              detail: (e instanceof Error ? e.message : String(e)).slice(0, 140),
            });
          }
        }
        return out;
      }
      throw err;
    }
  },

  async callGeminiStructured<T>(payload: {
    model: string;
    rotation?: "round_robin" | "failover";
    systemInstruction: string;
    userPrompt: string;
    jsonSchema: Record<string, unknown>;
  }): Promise<T> {
    try {
      return await callHost<T>("call_gemini_structured", payload);
    } catch (err) {
      if (err instanceof Error && /未知接口命令/.test(err.message)) {
        const keys = await callHost<string[]>("get_plain_gemini_keys");
        if (keys.length === 0) throw new Error("未配置 Gemini API Key");
        const { GoogleGenAI } = await import("@google/genai");
        let lastErr: unknown = null;
        for (const k of keys) {
          try {
            const ai = new GoogleGenAI({ apiKey: k });
            const interaction = await ai.interactions.create({
              model: payload.model || "gemini-3.8-flash",
              system_instruction: payload.systemInstruction,
              input: payload.userPrompt,
              response_format: {
                type: "text",
                mime_type: "application/json",
                schema: payload.jsonSchema,
              },
              generation_config: { max_output_tokens: 16384 },
              store: false,
            });
            const txt = (interaction.output_text || "").trim();
            if (!txt) throw new Error("Gemini 返回空内容");
            return JSON.parse(txt) as T;
          } catch (e) {
            lastErr = e;
          }
        }
        throw lastErr instanceof Error ? lastErr : new Error("Gemini 请求失败");
      }
      throw err;
    }
  },

  getPlainGeminiKeys(): Promise<string[]> {
    return callHost<string[]>("get_plain_gemini_keys");
  },

  async fetchPublicSheetXlsxBytes(spreadsheetId: string): Promise<Uint8Array> {
    const b64 = await callHost<string>("fetch_public_sheet_xlsx_base64", { spreadsheetId });
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) {
      out[i] = bin.charCodeAt(i);
    }
    return out;
  },

  appendDiagLog(line: string): Promise<{ ok: boolean }> {
    if (typeof window === "undefined") {
      return Promise.resolve({ ok: true });
    }
    return callHost<{ ok: boolean }>("append_diag_log", { line });
  },

  async readDocCache(fileId: string): Promise<Array<{ chinese: string; english: string; target: string }> | null> {
    if (typeof window === "undefined") return null;
    try {
      return await callHost<Array<{ chinese: string; english: string; target: string }> | null>("read_doc_cache", {
        fileId,
      });
    } catch {
      return null;
    }
  },

  async writeDocCache(
    fileId: string,
    paragraphs: Array<{ chinese: string; english: string; target: string }>,
  ): Promise<void> {
    if (typeof window === "undefined") return;
    try {
      await callHost<{ ok: boolean }>("write_doc_cache", { fileId, paragraphs });
    } catch {
      // non-fatal cache write failure
    }
  },
};
