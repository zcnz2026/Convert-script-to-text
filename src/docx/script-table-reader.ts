import { parseCsvToGrid } from "../engine/csv-sheet";
import type { ScriptColumnMap, ScriptRow, ScriptSheetDocument } from "../types/domain";
import { decodeXmlEntities } from "./docx-model";
import { unzipEntries } from "./zip-codec";

export interface ParsedSheetTab {
  name: string;
  rows: string[][];
}

function parseSharedStrings(xmlText: string | undefined): string[] {
  if (!xmlText) return [];
  const out: string[] = [];
  const siMatches = xmlText.match(/<si\b[\s\S]*?<\/si>/g) ?? [];
  for (const si of siMatches) {
    const tMatches = si.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g) ?? [];
    const txt = tMatches
      .map((m) => decodeXmlEntities(m.replace(/^<t(?:\s[^>]*)?>/, "").replace(/<\/t>$/, "")))
      .join("");
    out.push(txt);
  }
  return out;
}

function colLettersToZeroIndex(ref: string): number {
  const letters = ref.replace(/\d+/g, "").toUpperCase();
  let n = 0;
  for (let i = 0; i < letters.length; i += 1) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return Math.max(0, n - 1);
}

function parseWorksheetRows(sheetXml: string, sharedStrings: string[]): string[][] {
  const rows: string[][] = [];
  const rowMatches = sheetXml.match(/<row\b[\s\S]*?<\/row>/g) ?? [];
  for (const rowXml of rowMatches) {
    const rAttr = /\br="(\d+)"/.exec(rowXml);
    const rowIdx = rAttr ? Math.max(0, Number.parseInt(rAttr[1], 10) - 1) : rows.length;
    while (rows.length <= rowIdx) rows.push([]);
    const cells = rowXml.match(/<c\b[\s\S]*?(?:\/>|<\/c>)/g) ?? [];
    for (let ciFallback = 0; ciFallback < cells.length; ciFallback += 1) {
      const cXml = cells[ciFallback];
      const refMatch = /\br="([A-Z]+\d+)"/i.exec(cXml);
      const colIdx = refMatch ? colLettersToZeroIndex(refMatch[1]) : ciFallback;
      const typeMatch = /\bt="([^"]+)"/.exec(cXml);
      const cellType = typeMatch ? typeMatch[1] : "";

      let val = "";
      if (cellType === "inlineStr") {
        const tMatches = cXml.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g) ?? [];
        val = tMatches
          .map((m) => decodeXmlEntities(m.replace(/^<t(?:\s[^>]*)?>/, "").replace(/<\/t>$/, "")))
          .join("");
      } else {
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(cXml);
        const rawV = vMatch ? decodeXmlEntities(vMatch[1]) : "";
        if (cellType === "s") {
          const idx = Number.parseInt(rawV, 10);
          val = Number.isFinite(idx) ? (sharedStrings[idx] ?? "") : "";
        } else {
          val = rawV;
        }
      }
      while (rows[rowIdx].length <= colIdx) rows[rowIdx].push("");
      rows[rowIdx][colIdx] = val;
    }
  }
  return rows;
}

export async function readXlsxAllSheets(bytes: Uint8Array): Promise<ParsedSheetTab[]> {
  const entries = await unzipEntries(bytes);
  const dec = new TextDecoder("utf-8");

  const wbBytes = entries.get("xl/workbook.xml");
  if (!wbBytes) throw new Error("无效的 .xlsx 文件：缺少 xl/workbook.xml");
  const wbXml = dec.decode(wbBytes);

  const relsBytes = entries.get("xl/_rels/workbook.xml.rels");
  const relsXml = relsBytes ? dec.decode(relsBytes) : "";
  const relTargetMap = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = m[0];
    const idM = /\bId="([^"]+)"/.exec(tag);
    const tgtM = /\bTarget="([^"]+)"/.exec(tag);
    if (idM && tgtM) {
      const cleanTgt = tgtM[1].replace(/^\/+/, "");
      relTargetMap.set(idM[1], cleanTgt.startsWith("xl/") ? cleanTgt : `xl/${cleanTgt}`);
    }
  }

  const ssBytes = entries.get("xl/sharedStrings.xml");
  const sharedStrings = parseSharedStrings(ssBytes ? dec.decode(ssBytes) : undefined);

  const tabs: ParsedSheetTab[] = [];
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const tag = m[0];
    const nameM = /\bname="([^"]+)"/.exec(tag);
    const ridM = /\br:id="([^"]+)"/.exec(tag);
    const name = nameM ? decodeXmlEntities(nameM[1]) : `Sheet${tabs.length + 1}`;
    const targetPath = ridM ? relTargetMap.get(ridM[1]) : undefined;
    if (!targetPath) continue;
    const sheetBytes = entries.get(targetPath);
    if (!sheetBytes) continue;
    const rows = parseWorksheetRows(dec.decode(sheetBytes), sharedStrings);
    tabs.push({ name, rows });
  }

  return tabs;
}

export function readCsvGrid(csvText: string): string[][] {
  return parseCsvToGrid(csvText);
}

export function detectHeaderAndColumnMap(grid: string[][]): {
  headerRowIdx: number;
  columnMap: ScriptColumnMap;
  compoundCol: number;
  breakCol: number;
  extraNotesCol: number;
} {
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(8, grid.length); r += 1) {
    const row = grid[r] || [];
    const joined = row.map((c) => c.trim().toLowerCase()).join(" ");
    if (
      (joined.includes("chinese") || joined.includes("中文")) &&
      (joined.includes("english") || joined.includes("英文") || joined.includes("target"))
    ) {
      headerRowIdx = r;
      break;
    }
  }

  const hdr = (grid[headerRowIdx] || []).map((c) => c.trim().toLowerCase());
  const findCol = (patterns: RegExp[], fallback: number, rejectPat?: RegExp): number => {
    for (const pat of patterns) {
      const idx = hdr.findIndex((h) => pat.test(h) && (!rejectPat || !rejectPat.test(h)));
      if (idx >= 0) return idx;
    }
    return fallback;
  };

  const filterCategoryCol = findCol([/筛选|^filter$/i], 10);
  const needExtractFallback = filterCategoryCol === 11 ? -1 : 11;
  const NOT_OLD_DRAFT_RE = /改前|修改前|初稿|原稿|old|before|旧/i;
  const NON_TARGET_META_RE = /^(?:note|说明|备注|送翻备注|给录制|筛选|筛选列|filter|需要摘|复合声|断行|#)$/i;
  const rawTargetFallback = 6 < hdr.length && !NON_TARGET_META_RE.test(hdr[6] || "") ? 6 : -1;

  const columnMap: ScriptColumnMap = {
    line: findCol([/^line$/i, /^行/], 0),
    inTime: findCol([/in\s*time/i, /入点/], 1),
    outTime: findCol([/out\s*time/i, /出点/], 2),
    character: findCol([/character/i, /角色|人物|说话人/], 3),
    chinese: findCol([/^chinese$/i, /^中文/], 4, NOT_OLD_DRAFT_RE),
    english: findCol([/^english/i, /^英文/], 5, NOT_OLD_DRAFT_RE),
    targetLanguage: findCol(
      [
        /target\s*language/i,
        /最终稿|定稿|译文定稿/,
        /外文|译文|目标语/,
        /^(?:法语|西语|西班牙语|葡语|葡萄牙语|德语|俄语|韩语|日语|越语|越南语|印尼语|泰语|意语|意大利语|阿语|阿拉伯语|波兰语|乌语|乌克兰语|菲语|菲律宾语|荷语|荷兰语|罗语|罗马尼亚语|保语|保加利亚语|希语|希腊语|土语|土耳其语|缅语|缅甸语|柬语|高棉语|老挝语|尼泊尔语|印地语)/,
        /^(?:french|spanish|portuguese|german|russian|korean|japanese|vietnamese|indonesian|thai|italian|arabic|polish|ukrainian|tagalog|filipino|dutch|romanian|bulgarian|greek|turkish|burmese|khmer|lao|nepali|hindi)$/i,
      ],
      rawTargetFallback,
      NOT_OLD_DRAFT_RE,
    ),
    note: findCol([/^note$/i, /^说明$/], -1),
    remark: findCol([/^备注$/], 8),
    sendRemark: findCol([/送翻备注|给录制/], -1),
    filterCategory: filterCategoryCol,
    needExtract: findCol([/需要摘/], needExtractFallback),
  };

  const compoundCol = findCol([/复合声/], -1);
  const breakCol = findCol([/断行|#/], -1);
  const extraNotesCol = findCol([/^note$/i, /细节|规则/], -1);

  return { headerRowIdx, columnMap, compoundCol, breakCol, extraNotesCol };
}

export interface ExtendedScriptRow extends ScriptRow {
  compoundFlag?: string;
  breakMarker?: string;
  extraNote?: string;
}

export interface ExtendedScriptDocument extends ScriptSheetDocument {
  rows: ExtendedScriptRow[];
  sheetNames?: string[];
  selectedSheetName?: string;
}

export function gridToScriptDocument(
  title: string,
  grid: string[][],
  sheetNames?: string[],
  selectedSheetName?: string,
): ExtendedScriptDocument {
  const { headerRowIdx, columnMap, compoundCol, breakCol, extraNotesCol } =
    detectHeaderAndColumnMap(grid);

  const cell = (row: string[], idx: number) => (idx >= 0 ? (row[idx] ?? "").trim() : "");
  const rows: ExtendedScriptRow[] = [];

  for (let r = headerRowIdx + 1; r < grid.length; r += 1) {
    const raw = grid[r] || [];
    if (raw.every((c) => !c.trim())) continue;
    rows.push({
      rowIndex: r + 1,
      rawCells: raw,
      line: cell(raw, columnMap.line),
      inTime: cell(raw, columnMap.inTime),
      outTime: cell(raw, columnMap.outTime),
      character: cell(raw, columnMap.character),
      chinese: cell(raw, columnMap.chinese),
      english: cell(raw, columnMap.english),
      targetLanguage: cell(raw, columnMap.targetLanguage),
      note: cell(raw, columnMap.note),
      remark: cell(raw, columnMap.remark),
      sendRemark: cell(raw, columnMap.sendRemark),
      filterCategory: cell(raw, columnMap.filterCategory),
      needExtract: cell(raw, columnMap.needExtract),
      compoundFlag: compoundCol >= 0 ? cell(raw, compoundCol) : "",
      breakMarker: breakCol >= 0 ? cell(raw, breakCol) : "",
      extraNote: extraNotesCol >= 0 ? cell(raw, extraNotesCol) : "",
    });
  }

  return {
    title,
    headerRows: grid.slice(0, headerRowIdx + 1),
    columnMap,
    rows,
    sheetNames,
    selectedSheetName,
  };
}
