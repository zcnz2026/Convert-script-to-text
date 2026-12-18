import type { TokenProvider } from "./sheets-client";
import { parseGoogleResourceUrl } from "./url-parser";
import {
  type RichCellTextRun,
  type RichHandoffSourceScript,
  type RichScriptCell,
  isBlueHex,
  isGreenFillHex,
  isRedHex,
} from "../xlsx/handoff-xlsx";

const FOLDER_URL_RE = /drive\.google\.com\/drive\/(?:u\/\d+\/)?folders\/([A-Za-z0-9_-]{15,})/i;
const FOLDER_OPEN_ID_RE = /drive\.google\.com\/open\?[^#]*\bid=([A-Za-z0-9_-]{15,})/i;
const BARE_FOLDER_ID_RE = /^[A-Za-z0-9_-]{18,80}$/;

export function parseGoogleDriveFolderId(rawInput: string): string | null {
  const s = (rawInput || "").trim();
  if (!s) return null;
  const m1 = FOLDER_URL_RE.exec(s);
  if (m1) return m1[1];
  const m2 = FOLDER_OPEN_ID_RE.exec(s);
  if (m2) return m2[1];
  if (BARE_FOLDER_ID_RE.test(s)) return s;
  return null;
}

interface GsRgbColor {
  red?: number;
  green?: number;
  blue?: number;
}

function gsColorToHex(c?: GsRgbColor): string | undefined {
  if (!c) return undefined;
  const r = Math.round((c.red ?? 0) * 255);
  const g = Math.round((c.green ?? 0) * 255);
  const b = Math.round((c.blue ?? 0) * 255);
  const to2 = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, "0").toUpperCase();
  return `${to2(r)}${to2(g)}${to2(b)}`;
}

function hexToGsColor(hex: string): { red: number; green: number; blue: number } {
  const h = hex.replace(/^#/, "").slice(-6).toUpperCase();
  return {
    red: Number.parseInt(h.slice(0, 2), 16) / 255,
    green: Number.parseInt(h.slice(2, 4), 16) / 255,
    blue: Number.parseInt(h.slice(4, 6), 16) / 255,
  };
}

/**
 * Fetches a source Chinese-English Google Sheet `Script` tab WITH inline `textFormatRuns` (blue spans),
 * cell background colors (`00FF00` green rows), and font colors (`CC0000` / `0000FF`).
 */
export async function fetchRichHandoffScriptFromGoogleSheet(
  rawUrl: string,
  getToken: TokenProvider,
): Promise<RichHandoffSourceScript> {
  const parsed = parseGoogleResourceUrl(rawUrl, "sheet");
  if (!parsed || parsed.kind !== "sheet") {
    throw new Error(`无效的 Google 表格链接: ${rawUrl}`);
  }
  const token = await getToken();

  // 1. Fetch spreadsheet metadata to locate `Script` tab
  const metaResp = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(parsed.id)}?fields=properties.title,sheets.properties(sheetId,title)`,
    { headers: { Authorization: `Bearer ${token}` }, cache: "no-store" },
  );
  if (!metaResp.ok) {
    const detail = await metaResp.text().catch(() => "");
    throw new Error(`读取源 Google 表格失败 (HTTP ${metaResp.status}): ${detail.slice(0, 160)}`);
  }
  const meta = (await metaResp.json()) as {
    properties?: { title?: string };
    sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
  };
  const allTabs = (meta.sheets ?? []).map((s) => ({
    sheetId: s.properties?.sheetId ?? 0,
    title: s.properties?.title ?? "Sheet1",
  }));
  if (allTabs.length === 0) throw new Error("Google 表格没有任何工作表");

  const picked =
    (parsed.gid !== null ? allTabs.find((t) => t.sheetId === parsed.gid) : undefined) ??
    allTabs.find((t) => t.title.trim().toLowerCase() === "script") ??
    allTabs.find((t) => /script/i.test(t.title)) ??
    allTabs[0];

  const quotedRange = encodeURIComponent(`'${picked.title.replace(/'/g, "''")}'`);
  const fields = encodeURIComponent(
    "sheets(data(rowData(values(formattedValue,effectiveFormat(backgroundColor,textFormat(foregroundColor,foregroundColorStyle,bold)),textFormatRuns(startIndex,format(foregroundColor,foregroundColorStyle,bold))))))",
  );
  const gridResp = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(parsed.id)}?ranges=${quotedRange}&fields=${fields}`,
    { headers: { Authorization: `Bearer ${token}` }, cache: "no-store" },
  );
  if (!gridResp.ok) {
    const detail = await gridResp.text().catch(() => "");
    throw new Error(`读取 Script 工作表内容失败 (HTTP ${gridResp.status}): ${detail.slice(0, 160)}`);
  }

  interface GsFmt {
    foregroundColor?: GsRgbColor;
    foregroundColorStyle?: { rgbColor?: GsRgbColor };
    bold?: boolean;
  }
  const gridJson = (await gridResp.json()) as {
    sheets?: Array<{
      data?: Array<{
        rowData?: Array<{
          values?: Array<{
            formattedValue?: string;
            effectiveFormat?: {
              backgroundColor?: GsRgbColor;
              textFormat?: GsFmt;
            };
            textFormatRuns?: Array<{ startIndex?: number; format?: GsFmt }>;
          }>;
        }>;
      }>;
    }>;
  };

  const rowData = gridJson.sheets?.[0]?.data?.[0]?.rowData ?? [];
  const rows: RichScriptCell[][] = rowData.map((r) =>
    (r.values ?? []).map((v) => {
      const text = v.formattedValue ?? "";
      const bgHex = gsColorToHex(v.effectiveFormat?.backgroundColor);
      const tf = v.effectiveFormat?.textFormat;
      const fgHex = gsColorToHex(tf?.foregroundColorStyle?.rgbColor ?? tf?.foregroundColor);
      const bold = Boolean(tf?.bold);

      let runs: RichCellTextRun[] | undefined;
      if (v.textFormatRuns && v.textFormatRuns.length > 0 && text.length > 0) {
        const built: RichCellTextRun[] = [];
        for (let k = 0; k < v.textFormatRuns.length; k += 1) {
          const sIdx = v.textFormatRuns[k].startIndex ?? 0;
          const eIdx = k + 1 < v.textFormatRuns.length ? (v.textFormatRuns[k + 1].startIndex ?? text.length) : text.length;
          if (eIdx <= sIdx) continue;
          const rf = v.textFormatRuns[k].format;
          const rHex = gsColorToHex(rf?.foregroundColorStyle?.rgbColor ?? rf?.foregroundColor) ?? fgHex;
          built.push({
            text: text.slice(sIdx, eIdx),
            ...(rHex ? { colorHex: rHex } : {}),
            ...(rf?.bold ?? bold ? { bold: true } : {}),
          });
        }
        if (built.some((b) => b.colorHex && b.colorHex !== "000000")) {
          runs = built;
        }
      }

      return {
        text,
        ...(fgHex && fgHex !== "000000" ? { fontColorHex: fgHex } : {}),
        ...(bgHex && bgHex !== "FFFFFF" ? { fillColorHex: bgHex } : {}),
        ...(bold ? { bold: true } : {}),
        ...(runs ? { runs } : {}),
      };
    }),
  );

  const docTitle = meta.properties?.title || parsed.id;
  return {
    id: `${docTitle}::${picked.title}::${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    sourceName: docTitle,
    sheetName: picked.title,
    h1Text: (rows[0]?.[7]?.text ?? "").trim(),
    e3ChineseTitle: (rows[2]?.[4]?.text ?? "").trim(),
    f3EnglishTitle: (rows[2]?.[5]?.text ?? "").trim(),
    rows,
  };
}

/**
 * Exports a cloud Google Sheet handoff template as `.xlsx` bytes so local `.xlsx`/`.zip` downloads
 * also inherit the exact cloud template structure!
 */
export async function exportGoogleSheetTemplateAsXlsx(
  rawTemplateUrl: string,
  getToken: TokenProvider,
): Promise<Uint8Array> {
  const parsed = parseGoogleResourceUrl(rawTemplateUrl, "sheet");
  if (!parsed) throw new Error(`无效的送翻模版 Google 链接: ${rawTemplateUrl}`);
  const token = await getToken();
  const resp = await fetch(
    `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(parsed.id)}/export?mimeType=${encodeURIComponent("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}`,
    { headers: { Authorization: `Bearer ${token}` }, cache: "no-store" },
  );
  if (!resp.ok) {
    const detail = await resp.text().catch(() => "");
    throw new Error(`导出云端送翻模版失败 (HTTP ${resp.status}): ${detail.slice(0, 160)}`);
  }
  return new Uint8Array(await resp.arrayBuffer());
}

export interface CloudDeliveredHandoffFile {
  spreadsheetId: string;
  title: string;
  webViewUrl: string;
}

/**
 * Creates a finished handoff Google Sheet directly inside the user-specified Google Drive folder:
 * - Path A (when `templateSpreadsheetUrl` is configured): natively copies the cloud Google Sheet template into `folderId`
 *   (100% preserving Glossary internal hyperlink, hidden cols I/J, L-column dropdown pills, conditional rules) and batch-updates H1 + A3:J{lastRow}!
 * - Path B (when only a local/built-in `.xlsx` template is used): uploads `mergedXlsxBytes` into `folderId` and converts it to a native Google Sheet!
 */
export async function deliverHandoffWorkbookToDriveFolder(opts: {
  folderId: string;
  outputTitle: string;
  templateSpreadsheetUrl?: string;
  mergedXlsxBytes?: Uint8Array;
  sourceScript: RichHandoffSourceScript;
  updatedNotesByRowIndex: Map<number, string>;
  getToken: TokenProvider;
}): Promise<CloudDeliveredHandoffFile> {
  const {
    folderId,
    outputTitle,
    templateSpreadsheetUrl,
    mergedXlsxBytes,
    sourceScript,
    updatedNotesByRowIndex,
    getToken,
  } = opts;
  const token = await getToken();
  const parsedTpl = templateSpreadsheetUrl ? parseGoogleResourceUrl(templateSpreadsheetUrl, "sheet") : null;

  // Path B: Upload merged .xlsx and convert to Google Sheet inside folderId
  if (!parsedTpl) {
    if (!mergedXlsxBytes) {
      throw new Error("未提供云端送翻模版链接或本地合并 .xlsx 字节流");
    }
    const boundary = `handoff_mp_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const metaJson = JSON.stringify({
      name: outputTitle,
      mimeType: "application/vnd.google-apps.spreadsheet",
      parents: [folderId],
    });
    const enc = new TextEncoder();
    const headBytes = enc.encode(
      `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${metaJson}\r\n` +
        `--${boundary}\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n`,
    );
    const tailBytes = enc.encode(`\r\n--${boundary}--`);
    const body = new Uint8Array(headBytes.length + mergedXlsxBytes.length + tailBytes.length);
    body.set(headBytes, 0);
    body.set(mergedXlsxBytes, headBytes.length);
    body.set(tailBytes, headBytes.length + mergedXlsxBytes.length);

    const upResp = await fetch(
      `https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id,name,webViewLink`,
      {
        method: "POST",
        headers: {
          Authorization: `Bearer ${token}`,
          "Content-Type": `multipart/related; boundary=${boundary}`,
        },
        body,
      },
    );
    if (!upResp.ok) {
      const detail = await upResp.text().catch(() => "");
      if (upResp.status === 403) {
        throw new Error(
          `写入 Google 云端文件夹权限不足 (HTTP 403)：请点右上角「设置与云端库 → 重新授权登录」开启云端文件夹写入权限，并确认该文件夹允许当前账号新建文件。`,
        );
      }
      throw new Error(`上传到 Google 云端文件夹失败 (HTTP ${upResp.status}): ${detail.slice(0, 160)}`);
    }
    const created = (await upResp.json()) as { id: string; name?: string; webViewLink?: string };
    return {
      spreadsheetId: created.id,
      title: created.name || outputTitle,
      webViewUrl: created.webViewLink || `https://docs.google.com/spreadsheets/d/${created.id}/edit`,
    };
  }

  // Path A: Native Drive copy of `parsedTpl.id` into `[folderId]` + `spreadsheets.batchUpdate`
  const copyResp = await fetch(
    `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(parsedTpl.id)}/copy?supportsAllDrives=true&fields=id,name,webViewLink`,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        name: outputTitle,
        parents: [folderId],
      }),
    },
  );
  if (!copyResp.ok) {
    const detail = await copyResp.text().catch(() => "");
    if (copyResp.status === 403) {
      throw new Error(
        `复制送翻模版到指定 Google 云端文件夹权限不足 (HTTP 403)：请点右上角「设置与云端库 → 重新授权登录」开启云端写入权限，并确认您对该云端文件夹有编辑权限。`,
      );
    }
    throw new Error(`云端复制送翻模版失败 (HTTP ${copyResp.status}): ${detail.slice(0, 160)}`);
  }
  const copied = (await copyResp.json()) as { id: string; name?: string; webViewLink?: string };
  const newSheetFileId = copied.id;

  // Read target spreadsheet sheets metadata to locate `Script` sheetId & rowCount
  const metaResp = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(newSheetFileId)}?fields=sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))`,
    { headers: { Authorization: `Bearer ${token}` }, cache: "no-store" },
  );
  if (!metaResp.ok) {
    const detail = await metaResp.text().catch(() => "");
    throw new Error(`读取新建送翻表格元数据失败 (HTTP ${metaResp.status}): ${detail.slice(0, 160)}`);
  }
  const meta = (await metaResp.json()) as {
    sheets?: Array<{
      properties?: {
        sheetId?: number;
        title?: string;
        gridProperties?: { rowCount?: number; columnCount?: number };
      };
    }>;
  };
  const allSheets = meta.sheets ?? [];
  const targetSheet =
    allSheets.find((s) => (s.properties?.title || "").trim().toLowerCase() === "script") ??
    allSheets.find((s) => /script/i.test(s.properties?.title || "")) ??
    allSheets[0];
  const sheetId = targetSheet?.properties?.sheetId ?? 0;
  const existingRowCount = targetSheet?.properties?.gridProperties?.rowCount ?? 260;
  const neededRowCount = Math.max(3, sourceScript.rows.length);

  const requests: Array<Record<string, unknown>> = [];

  if (neededRowCount > existingRowCount) {
    requests.push({
      appendDimension: {
        sheetId,
        dimension: "ROWS",
        length: neededRowCount - existingRowCount,
      },
    });
  }

  // 1. Update H1 text (Row index 0, Col index 7) preserving H1's existing format
  if (sourceScript.h1Text) {
    requests.push({
      updateCells: {
        range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 7, endColumnIndex: 8 },
        rows: [{ values: [{ userEnteredValue: { stringValue: sourceScript.h1Text } }] }],
        fields: "userEnteredValue",
      },
    });
  }

  // 2. Build rich rowData for Rows 3..neededRowCount (0-based row indices 2..neededRowCount-1, columns 0..9 = A..J)
  const thinBlack = { style: "SOLID", color: { red: 0, green: 0, blue: 0 } };
  const fullBorders = { top: thinBlack, bottom: thinBlack, left: thinBlack, right: thinBlack };

  const gsRows = [];
  for (let rIdx = 2; rIdx < neededRowCount; rIdx += 1) {
    const srcRow = sourceScript.rows[rIdx] || [];
    const rowGreen = srcRow.slice(0, 10).some((c) => isGreenFillHex(c?.fillColorHex));
    const values = [];

    for (let ci = 0; ci < 10; ci += 1) {
      let cell = srcRow[ci];
      if (ci === 7 && updatedNotesByRowIndex.has(rIdx)) {
        const nextNote = updatedNotesByRowIndex.get(rIdx)!;
        if (!cell || cell.text !== nextNote) {
          cell = { text: nextNote, ...(cell?.fillColorHex ? { fillColorHex: cell.fillColorHex } : {}) };
        }
      }

      const txt = cell?.text ?? "";
      const isNumLine = ci === 0 && /^\d+(?:\.0)?$/.test(txt.trim());
      const cellGreen = rowGreen || isGreenFillHex(cell?.fillColorHex);
      const cellRed = !cell?.runs && isRedHex(cell?.fontColorHex);
      const cellBlue = !cell?.runs && isBlueHex(cell?.fontColorHex);

      const fgColor = cellRed
        ? hexToGsColor("CC0000")
        : cellBlue
          ? hexToGsColor("0000FF")
          : { red: 0, green: 0, blue: 0 };

      let textFormatRuns: Array<{ startIndex: number; format: Record<string, unknown> }> | undefined;
      if (cell?.runs && cell.runs.length > 0 && txt.length > 0) {
        textFormatRuns = [];
        let offset = 0;
        for (const run of cell.runs) {
          if (!run.text) continue;
          textFormatRuns.push({
            startIndex: offset,
            format: {
              foregroundColor: run.colorHex ? hexToGsColor(run.colorHex) : { red: 0, green: 0, blue: 0 },
              bold: Boolean(run.bold),
              fontFamily: "Times New Roman",
              fontSize: 12,
            },
          });
          offset += run.text.length;
        }
      }

      values.push({
        userEnteredValue: isNumLine
          ? { numberValue: Number.parseFloat(txt.trim()) }
          : { stringValue: txt },
        userEnteredFormat: {
          backgroundColor: cellGreen ? hexToGsColor("00FF00") : { red: 1, green: 1, blue: 1 },
          borders: fullBorders,
          horizontalAlignment: ci <= 3 ? "CENTER" : "LEFT",
          verticalAlignment: "MIDDLE",
          wrapStrategy: "WRAP",
          textFormat: {
            fontFamily: "Times New Roman",
            fontSize: 12,
            bold: Boolean(cell?.bold || cellRed),
            foregroundColor: fgColor,
          },
        },
        ...(textFormatRuns && textFormatRuns.length > 0 ? { textFormatRuns } : {}),
      });
    }
    gsRows.push({ values });
  }

  requests.push({
    updateCells: {
      range: {
        sheetId,
        startRowIndex: 2,
        endRowIndex: neededRowCount,
        startColumnIndex: 0,
        endColumnIndex: 10,
      },
      rows: gsRows,
      fields: "userEnteredValue,userEnteredFormat,textFormatRuns",
    },
  });

  // Delete trailing blank template rows beyond neededRowCount so the table ends cleanly at the final line
  if (existingRowCount > neededRowCount + 1) {
    requests.push({
      deleteDimension: {
        range: {
          sheetId,
          dimension: "ROWS",
          startIndex: neededRowCount,
          endIndex: existingRowCount,
        },
      },
    });
  }

  const batchResp = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(newSheetFileId)}:batchUpdate`,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ requests }),
    },
  );
  if (!batchResp.ok) {
    const detail = await batchResp.text().catch(() => "");
    throw new Error(`写入云端送翻表格数据失败 (HTTP ${batchResp.status}): ${detail.slice(0, 160)}`);
  }

  return {
    spreadsheetId: newSheetFileId,
    title: copied.name || outputTitle,
    webViewUrl: copied.webViewLink || `https://docs.google.com/spreadsheets/d/${newSheetFileId}/edit`,
  };
}
