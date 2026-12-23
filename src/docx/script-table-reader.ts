import { parseCsvToGrid } from "../engine/csv-sheet";
import type { ScriptColumnMap, ScriptRow, ScriptSheetDocument } from "../types/domain";
import { decodeXmlEntities } from "./docx-model";
import { unzipEntries } from "./zip-codec";

export interface ParsedSheetTab {
  name: string;
  rows: string[][];
}

export interface RichParsedSheetCell {
  text: string;
  url?: string;
}

export interface RichParsedSheetTab {
  name: string;
  rows: RichParsedSheetCell[][];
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

export async function readXlsxRichSheets(bytes: Uint8Array): Promise<RichParsedSheetTab[]> {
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

  const tabs: RichParsedSheetTab[] = [];
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const tag = m[0];
    const nameM = /\bname="([^"]+)"/.exec(tag);
    const ridM = /\br:id="([^"]+)"/.exec(tag);
    const name = nameM ? decodeXmlEntities(nameM[1]) : `Sheet${tabs.length + 1}`;
    const targetPath = ridM ? relTargetMap.get(ridM[1]) : undefined;
    if (!targetPath) continue;
    const sheetBytes = entries.get(targetPath);
    if (!sheetBytes) continue;
    const sheetXml = dec.decode(sheetBytes);

    // Resolve worksheet-level external hyperlinks (`xl/worksheets/_rels/sheetN.xml.rels`)
    const slashIdx = targetPath.lastIndexOf("/");
    const dirPart = slashIdx >= 0 ? targetPath.slice(0, slashIdx) : "xl/worksheets";
    const basePart = slashIdx >= 0 ? targetPath.slice(slashIdx + 1) : targetPath;
    const sheetRelsBytes = entries.get(`${dirPart}/_rels/${basePart}.rels`);
    const sheetRidUrlMap = new Map<string, string>();
    if (sheetRelsBytes) {
      const sheetRelsXml = dec.decode(sheetRelsBytes);
      for (const rm of sheetRelsXml.matchAll(/<Relationship\b[^>]*>/g)) {
        const rTag = rm[0];
        const idM = /\bId="([^"]+)"/.exec(rTag);
        const tgtM = /\bTarget="([^"]+)"/.exec(rTag);
        if (idM && tgtM && /^https?:\/\//i.test(decodeXmlEntities(tgtM[1]))) {
          sheetRidUrlMap.set(idM[1], decodeXmlEntities(tgtM[1]));
        }
      }
    }

    const cellRefUrlMap = new Map<string, string>();
    for (const hm of sheetXml.matchAll(/<hyperlink\b[^>]*>/g)) {
      const hTag = hm[0];
      const refM = /\bref="([A-Z]+\d+)"/i.exec(hTag);
      const hrIdM = /\br:id="([^"]+)"/.exec(hTag);
      const locM = /\blocation="([^"]+)"/.exec(hTag);
      if (refM) {
        const u = (hrIdM ? sheetRidUrlMap.get(hrIdM[1]) : undefined) || (locM && /^https?:\/\//i.test(locM[1]) ? decodeXmlEntities(locM[1]) : undefined);
        if (u) cellRefUrlMap.set(refM[1].toUpperCase(), u);
      }
    }

    const plainRows = parseWorksheetRows(sheetXml, sharedStrings);
    // Also extract HYPERLINK("https://...", "label") formula URLs per cell ref (matching self-closing <c .../> too so we never span across blank cells!)
    for (const cXml of sheetXml.match(/<c\b[\s\S]*?(?:\/>|<\/c>)/g) ?? []) {
      const refM = /\br="([A-Z]+\d+)"/i.exec(cXml);
      const fM = /<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/.exec(cXml);
      if (refM && fM) {
        const formula = decodeXmlEntities(fM[1]);
        const hlM = /HYPERLINK\s*\(\s*"(https?:\/\/[^"]+)"/i.exec(formula);
        if (hlM && !cellRefUrlMap.has(refM[1].toUpperCase())) {
          cellRefUrlMap.set(refM[1].toUpperCase(), hlM[1]);
        }
      }
    }

    const indexToLetters = (colIdx0: number): string => {
      let n = colIdx0 + 1;
      let s = "";
      while (n > 0) {
        const rem = (n - 1) % 26;
        s = String.fromCharCode(65 + rem) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    };

    const richRows: RichParsedSheetCell[][] = plainRows.map((row, rIdx) =>
      row.map((txt, cIdx) => {
        const ref = `${indexToLetters(cIdx)}${rIdx + 1}`;
        const url = cellRefUrlMap.get(ref);
        return url ? { text: txt, url } : { text: txt };
      }),
    );
    tabs.push({ name, rows: richRows });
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
  subtitleRemarkCol: number;
} {
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(8, grid.length); r += 1) {
    const row = grid[r] || [];
    const joined = row.map((c) => c.trim().toLowerCase()).join(" ");
    if (
      (joined.includes("chinese") || joined.includes("中文")) &&
      (joined.includes("english") || joined.includes("英文") || joined.includes("target") || joined.includes("最终") || joined.includes("定稿"))
    ) {
      headerRowIdx = r;
      break;
    }
  }

  const hdr = (grid[headerRowIdx] || []).map((c) => c.trim().toLowerCase());
  const sampleRows = grid.slice(headerRowIdx + 1, Math.min(grid.length, headerRowIdx + 20));
  const findCol = (patterns: RegExp[], fallback: number, rejectPat?: RegExp): number => {
    for (const pat of patterns) {
      const matches: number[] = [];
      hdr.forEach((h, idx) => {
        if (pat.test(h) && (!rejectPat || !rejectPat.test(h))) matches.push(idx);
      });
      if (matches.length === 1) return matches[0];
      if (matches.length > 1) {
        // Disambiguate duplicate headers (e.g. two columns named "韩文最终 20261218" where the 2nd is Chinese back-translation)
        const wantsKorean = matches.some((idx) => /韩|朝鲜|korean/i.test(hdr[idx] || ""));
        if (wantsKorean) {
          const hangulIdx = matches.find((idx) =>
            sampleRows.some((r) => /[\uAC00-\uD7AF]/.test(r[idx] || "")),
          );
          if (hangulIdx !== undefined) return hangulIdx;
        }
        const nonPureHanziIdx = matches.find((idx) =>
          sampleRows.some((r) => {
            const v = (r[idx] || "").trim();
            return v.length > 0 && !/^[\u4E00-\u9FFF\u3000-\u303F\uFF00-\uFFEF0-9\s.,!?;:'"“”‘’()（）—\-]+$/.test(v);
          }),
        );
        return nonPureHanziIdx !== undefined ? nonPureHanziIdx : matches[0];
      }
    }
    return fallback;
  };

  const filterCategoryCol = findCol([/筛选|^filter$/i], 10);
  const needExtractFallback = filterCategoryCol === 11 ? -1 : 11;
  const NOT_OLD_DRAFT_RE =
    /改前|修改前|初稿|原稿|未通读|整理中|过程|拼音|音标|罗马音|pinyin|roman|回译|断行|底稿|原声音频|音频字幕|old|before|旧/i;
  const NON_TARGET_META_RE =
    /^(?:note|notes|说明|备注|备注问题|送翻备注|给录制|给录制人员备注|字幕备注|筛选|筛选列|filter|需要摘|复合声|附和声|断行|#)$/i;

  const chineseCol = findCol([/^chinese$/i, /^中文/], 4, NOT_OLD_DRAFT_RE);
  const englishCol = findCol([/^english/i, /^英文/], 5, NOT_OLD_DRAFT_RE);

  let rawTargetFallback = -1;
  for (const candIdx of [6, 7]) {
    if (
      candIdx < hdr.length &&
      candIdx !== chineseCol &&
      candIdx !== englishCol &&
      hdr[candIdx] &&
      !NON_TARGET_META_RE.test(hdr[candIdx] || "") &&
      !NOT_OLD_DRAFT_RE.test(hdr[candIdx] || "")
    ) {
      rawTargetFallback = candIdx;
      break;
    }
  }

  const columnMap: ScriptColumnMap = {
    line: findCol([/^line$/i, /^行/], 0),
    inTime: findCol([/in\s*time/i, /入点/], 1),
    outTime: findCol([/out\s*time/i, /出点/], 2),
    character: findCol([/character/i, /角色|人物|说话人/], 3),
    chinese: chineseCol,
    english: englishCol,
    targetLanguage: findCol(
      [
        /target\s*language/i,
        /通读定稿|译文定稿|最终稿|定稿|final\s*version|(?:最终|final)/i,
        /外文|译文|目标语/,
        /^(?:法语|法文|西语|美西语|拉美西语|西班牙语|葡语|葡萄牙语|德语|德文|俄语|俄文|韩语|韩文|朝鲜语|日语|日文|越语|越南语|印尼语|泰语|泰文|意语|意大利语|阿语|阿拉伯语|波兰语|波语|乌语|乌克兰语|菲语|菲律宾语|荷语|荷兰语|罗语|罗马尼亚语|保语|保加利亚语|希语|腊语|希腊语|土语|土耳其语|缅语|缅甸语|柬语|高棉语|老挝语|尼泊尔语|印地语|克语|克罗语|克罗地亚|亚美尼亚|亚语|格鲁吉亚|塞语|塞尔维亚|斯洛伐克|马扎尔|匈牙利|蒙语|蒙文|苗语|斯瓦希里|希伯来)/,
        /^(?:french|spanish|portuguese|german|russian|korean|japanese|vietnamese|indonesian|thai|italian|arabic|polish|ukrainian|tagalog|filipino|dutch|romanian|bulgarian|greek|turkish|burmese|khmer|lao|nepali|hindi|croatian|armenian|georgian|serbian|slovak|hungarian|mongolian|hmong|swahili|hebrew)$/i,
      ],
      rawTargetFallback,
      NOT_OLD_DRAFT_RE,
    ),
    note: findCol([/^notes?$/i, /^说明$/], -1),
    remark: findCol([/^备注$/], 8),
    sendRemark: findCol([/送翻备注|给录制/], -1),
    filterCategory: filterCategoryCol,
    needExtract: findCol([/需要摘/], needExtractFallback),
  };

  const compoundCol = findCol([/复合声|附和声/], -1);
  const breakCol = findCol([/断行|#/], -1);
  const extraNotesCol = findCol([/^notes?$/i, /细节|规则/], -1);
  const subtitleRemarkCol = findCol([/字幕备注/], -1);

  return { headerRowIdx, columnMap, compoundCol, breakCol, extraNotesCol, subtitleRemarkCol };
}

export interface ExtendedScriptRow extends ScriptRow {
  compoundFlag?: string;
  breakMarker?: string;
  extraNote?: string;
  subtitleRemark?: string;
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
  const { headerRowIdx, columnMap, compoundCol, breakCol, extraNotesCol, subtitleRemarkCol } =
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
      subtitleRemark: subtitleRemarkCol >= 0 ? cell(raw, subtitleRemarkCol) : "",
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
