import type { ArticleParagraph } from "../catalog/catalog-types";
import { diagLog } from "../platform/diag-log";
import {
  extractDocumentXmlFromDocxBytes,
  parseDocxDocumentXml,
} from "./docx-drive-client";
import type { TokenProvider } from "./sheets-client";

function formatGoogleApi403Message(apiLabel: string, resourceId: string, status: number, rawBody: string): string {
  let apiMessage = "";
  let reason = "";
  try {
    const parsed = JSON.parse(rawBody) as {
      error?: {
        message?: string;
        status?: string;
        errors?: Array<{ reason?: string; message?: string }>;
        details?: Array<{ reason?: string }>;
      };
    };
    apiMessage = parsed.error?.message ?? "";
    reason =
      parsed.error?.details?.find((d) => d.reason)?.reason ??
      parsed.error?.errors?.[0]?.reason ??
      parsed.error?.status ??
      "";
  } catch {
    apiMessage = rawBody.slice(0, 200);
  }

  diagLog.error(apiLabel, `HTTP ${status} (id=${resourceId}, reason=${reason || "unknown"})`, apiMessage || rawBody.slice(0, 300));

  if (/SERVICE_DISABLED|has not been used in project|is disabled/i.test(`${reason} ${apiMessage}`)) {
    return `${apiLabel}尚未在您的 Google Cloud 项目中启用 (HTTP ${status})，请在 Google Cloud 控制台启用 ${apiLabel} 后重试。原始信息: ${apiMessage.slice(0, 140)}`;
  }
  if (/ACCESS_TOKEN_SCOPE_INSUFFICIENT|insufficient.*scope|insufficientPermissions/i.test(`${reason} ${apiMessage}`)) {
    return `当前 Google 登录令牌权限范围不足 (HTTP ${status})，请点击右上角「退出登录」后重新授权，并在 Google 授权页勾选全部权限复选框。原始信息: ${apiMessage.slice(0, 140)}`;
  }
  return `${apiLabel}读取失败 (HTTP ${status}, 文档ID: ${resourceId})：${apiMessage.slice(0, 180) || "无权访问该文档，请确认当前登录邮箱对该单篇文档拥有查看权限"}`;
}

interface DocStructuralElement {
  paragraph?: {
    elements?: Array<{ textRun?: { content?: string } }>;
  };
  table?: {
    tableRows?: Array<{
      tableCells?: Array<{
        content?: DocStructuralElement[];
      }>;
    }>;
  };
}

export interface ManuscriptColumnOrder {
  zhCol1Based: number;
  enCol1Based: number;
  targetCol1Based: number;
}

const DEFAULT_MANUSCRIPT_COLS: ManuscriptColumnOrder = {
  zhCol1Based: 1,
  enCol1Based: 2,
  targetCol1Based: 3,
};

function extractElementsText(elements: DocStructuralElement[] = []): string {
  const parts: string[] = [];
  for (const el of elements) {
    if (el.paragraph?.elements) {
      const line = el.paragraph.elements
        .map((e) => e.textRun?.content ?? "")
        .join("")
        .replace(/\u000b/g, "\n")
        .trim();
      if (line) parts.push(line);
    }
  }
  return parts.join("\n").trim();
}

export class GoogleDocsClient {
  private getToken: TokenProvider;
  private fetchFn: typeof fetch;

  constructor(getToken: TokenProvider, fetchFn?: typeof fetch) {
    this.getToken = getToken;
    this.fetchFn = fetchFn
      ? (input, init) => fetchFn(input, init)
      : (input, init) => globalThis.fetch(input, init);
  }

  async fetchArticleParagraphs(
    documentId: string,
    cols: ManuscriptColumnOrder = DEFAULT_MANUSCRIPT_COLS,
  ): Promise<ArticleParagraph[]> {
    const token = await this.getToken();
    const docsUrl = `https://docs.googleapis.com/v1/documents/${encodeURIComponent(documentId)}`;
    const resp = await this.fetchFn(docsUrl, {
      cache: "no-store",
      headers: { Authorization: `Bearer ${token}` },
    });

    if (resp.ok) {
      const doc = (await resp.json()) as {
        body?: { content?: DocStructuralElement[] };
      };
      return this.parseNativeDocBody(doc.body?.content ?? [], cols);
    }

    const docsErrBody = await resp.text().catch(() => "");
    if (resp.status === 400 || resp.status === 403 || resp.status === 404 || resp.status === 415) {
      diagLog.info(
        "Google Docs/Drive",
        `单篇 ${documentId} 按 Drive .docx 二进制或导出方式实时读取 (Docs HTTP ${resp.status})`,
      );
      try {
        return await this.fetchDriveDocxParagraphs(documentId, token, cols);
      } catch (driveErr) {
        throw driveErr instanceof Error
          ? driveErr
          : new Error(formatGoogleApi403Message("Google Docs API", documentId, resp.status, docsErrBody));
      }
    }

    throw new Error(formatGoogleApi403Message("Google Docs API", documentId, resp.status, docsErrBody));
  }

  async searchDriveFilesByFullText(
    queryText: string,
    maxResults = 5,
  ): Promise<Array<{ id: string; name: string; mimeType: string; webViewLink?: string }>> {
    const clean = (queryText || "").replace(/['\\]/g, " ").trim().slice(0, 80);
    if (!clean) return [];
    const token = await this.getToken();
    const q = `fullText contains '${clean}' and trashed = false`;
    const params = new URLSearchParams({
      q,
      pageSize: String(Math.min(Math.max(1, maxResults), 20)),
      supportsAllDrives: "true",
      includeItemsFromAllDrives: "true",
      fields: "files(id,name,mimeType,webViewLink)",
    });
    const url = `https://www.googleapis.com/drive/v3/files?${params.toString()}`;
    const resp = await this.fetchFn(url, {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!resp.ok) {
      const rawBody = await resp.text().catch(() => "");
      diagLog.warn("Drive 全文检索", `HTTP ${resp.status}: ${rawBody.slice(0, 200)}`);
      return [];
    }
    const data = (await resp.json()) as {
      files?: Array<{ id?: string; name?: string; mimeType?: string; webViewLink?: string }>;
    };
    return (data.files ?? [])
      .filter((f): f is { id: string; name: string; mimeType: string; webViewLink?: string } =>
        Boolean(f.id && f.name && f.mimeType),
      );
  }

  private parseNativeDocBody(
    bodyContent: DocStructuralElement[],
    cols: ManuscriptColumnOrder,
  ): ArticleParagraph[] {
    const paragraphs: ArticleParagraph[] = [];
    const isDefaultOrder =
      cols.zhCol1Based === 1 && cols.enCol1Based === 2 && cols.targetCol1Based === 3;
    for (const block of bodyContent) {
      if (block.table?.tableRows) {
        for (const tr of block.table.tableRows) {
          const cells = (tr.tableCells ?? []).map((tc) =>
            extractElementsText(tc.content),
          );
          if (
            isDefaultOrder &&
            cells.length >= 4 &&
            /^(?:\d{1,4}[.、)）]?|序号|编号|段落|No\.?)$/i.test((cells[0] ?? "").trim()) &&
            /[\u4e00-\u9fff]/.test(cells[1] ?? "") &&
            (cells[3] ?? "").trim()
          ) {
            if (/^(?:序号|编号|段落|No\.?)$/i.test((cells[0] ?? "").trim())) continue;
            paragraphs.push({
              chinese: cells[1] ?? "",
              english: cells[2] ?? "",
              target: cells[3] ?? "",
            });
            continue;
          }
          const target = cells[cols.targetCol1Based - 1] ?? "";
          if (target) {
            paragraphs.push({
              chinese: cells[cols.zhCol1Based - 1] ?? "",
              english: cells[cols.enCol1Based - 1] ?? "",
              target,
            });
          } else if (cells.length === 2 && cells[1]) {
            paragraphs.push({ chinese: cells[0], english: "", target: cells[1] });
          }
        }
      } else if (block.paragraph) {
        const txt = extractElementsText([block]);
        if (txt) {
          paragraphs.push({ chinese: "", english: "", target: txt });
        }
      }
    }
    return paragraphs;
  }

  private async fetchDriveDocxParagraphs(
    fileId: string,
    token: string,
    cols: ManuscriptColumnOrder,
  ): Promise<ArticleParagraph[]> {
    const driveUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media&supportsAllDrives=true`;
    let resp = await this.fetchFn(driveUrl, {
      cache: "no-store",
      headers: { Authorization: `Bearer ${token}` },
    });

    if (!resp.ok && (resp.status === 403 || resp.status === 400)) {
      const firstErrBody = await resp.text().catch(() => "");
      if (/fileNotDownloadable|binary content|exportLinks/i.test(firstErrBody)) {
        const docxMime = encodeURIComponent(
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        );
        const exportUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}/export?mimeType=${docxMime}`;
        resp = await this.fetchFn(exportUrl, {
          cache: "no-store",
          headers: { Authorization: `Bearer ${token}` },
        });
      } else {
        throw new Error(formatGoogleApi403Message("Google Drive API (.docx)", fileId, resp.status, firstErrBody));
      }
    }

    if (!resp.ok) {
      const rawBody = await resp.text().catch(() => "");
      throw new Error(formatGoogleApi403Message("Google Drive API (.docx)", fileId, resp.status, rawBody));
    }
    const buf = new Uint8Array(await resp.arrayBuffer());
    const xml = await extractDocumentXmlFromDocxBytes(buf);
    return parseDocxDocumentXml(
      xml,
      cols.zhCol1Based,
      cols.enCol1Based,
      cols.targetCol1Based,
    );
  }

  /**
   * Downloads or exports a Google Doc / Google Drive `.docx` file as rich `.docx` binary bytes
   * (preserving full 2-column / 3-column table formatting, colors, bolding, and font sizes).
   */
  async fetchDocxBinaryWithMeta(
    fileId: string,
  ): Promise<{ fileName: string; bytes: Uint8Array }> {
    const token = await this.getToken();
    let fileName = `${fileId}.docx`;
    let mimeType = "";

    try {
      const metaUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?fields=name,mimeType&supportsAllDrives=true`;
      const metaResp = await this.fetchFn(metaUrl, {
        cache: "no-store",
        headers: { Authorization: `Bearer ${token}` },
      });
      if (metaResp.ok) {
        const meta = (await metaResp.json()) as { name?: string; mimeType?: string };
        if (meta.name) {
          fileName = meta.name.toLowerCase().endsWith(".docx") ? meta.name : `${meta.name}.docx`;
        }
        mimeType = meta.mimeType ?? "";
      }
    } catch {
      // non-fatal metadata lookup
    }

    const docxMime = encodeURIComponent(
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    );
    const exportUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}/export?mimeType=${docxMime}`;
    const mediaUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media&supportsAllDrives=true`;

    let resp: Response;
    if (mimeType === "application/vnd.google-apps.document") {
      resp = await this.fetchFn(exportUrl, {
        cache: "no-store",
        headers: { Authorization: `Bearer ${token}` },
      });
    } else {
      resp = await this.fetchFn(mediaUrl, {
        cache: "no-store",
        headers: { Authorization: `Bearer ${token}` },
      });
      if (!resp.ok && (resp.status === 403 || resp.status === 400)) {
        const firstErrBody = await resp.text().catch(() => "");
        if (/fileNotDownloadable|binary content|exportLinks/i.test(firstErrBody)) {
          resp = await this.fetchFn(exportUrl, {
            cache: "no-store",
            headers: { Authorization: `Bearer ${token}` },
          });
        } else {
          throw new Error(formatGoogleApi403Message("Google Drive API (.docx)", fileId, resp.status, firstErrBody));
        }
      }
    }

    if (!resp.ok) {
      const rawBody = await resp.text().catch(() => "");
      throw new Error(formatGoogleApi403Message("Google Drive API (.docx)", fileId, resp.status, rawBody));
    }

    return {
      fileName,
      bytes: new Uint8Array(await resp.arrayBuffer()),
    };
  }
}
