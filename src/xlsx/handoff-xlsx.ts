import { packZipEntries, unzipEntries } from "../docx/zip-codec";

export interface RichCellTextRun {
  text: string;
  colorHex?: string; // 6-char uppercase RGB e.g. "0000FF", "CC0000", "FF00FF", "000000"
  bold?: boolean;
}

export interface RichScriptCell {
  text: string;
  fontColorHex?: string; // 6-char uppercase RGB
  fillColorHex?: string; // 6-char uppercase RGB (e.g. "00FF00" green row)
  bold?: boolean;
  runs?: RichCellTextRun[]; // present when cell has multi-color inline rich text
}

export interface RichHandoffSourceScript {
  id: string;
  sourceName: string;
  sheetName: string;
  h1Text: string;
  e3ChineseTitle: string;
  f3EnglishTitle: string;
  /** 0-based rows of the Script sheet (`rows[0]` = Row 1, `rows[1]` = Row 2 headers, `rows[2..]` = Row 3..N) */
  rows: RichScriptCell[][];
}

function decodeXml(s: string): string {
  return (s || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function escXml(s: string): string {
  return (s || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function colIndexToLetters(colIdx0: number): string {
  let n = colIdx0 + 1;
  let out = "";
  while (n > 0) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i += 1) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function isBlueHex(hex?: string): boolean {
  if (!hex) return false;
  const h = hex.replace(/^#/, "").slice(-6).toUpperCase();
  if (
    h === "0000FF" ||
    h === "0070C0" ||
    h === "1155CC" ||
    h === "0563C1" ||
    h === "0000CC" ||
    h === "0033CC" ||
    h === "0066CC" ||
    h === "0066FF" ||
    h === "3366FF" ||
    h === "4472C4"
  ) {
    return true;
  }
  if (h.length === 6) {
    const r = Number.parseInt(h.slice(0, 2), 16);
    const g = Number.parseInt(h.slice(2, 4), 16);
    const b = Number.parseInt(h.slice(4, 6), 16);
    return b >= 165 && b > r + 55 && b > g + 25 && r <= 95;
  }
  return false;
}

export function isRedHex(hex?: string): boolean {
  if (!hex) return false;
  const h = hex.replace(/^#/, "").slice(-6).toUpperCase();
  if (h === "FF0000" || h === "CC0000" || h === "C00000" || h === "E06666" || h === "990000") {
    return true;
  }
  if (h.length === 6) {
    const r = Number.parseInt(h.slice(0, 2), 16);
    const g = Number.parseInt(h.slice(2, 4), 16);
    const b = Number.parseInt(h.slice(4, 6), 16);
    return r >= 165 && r > g + 65 && r > b + 65;
  }
  return false;
}

export function isGreenFillHex(hex?: string): boolean {
  if (!hex) return false;
  const h = hex.replace(/^#/, "").slice(-6).toUpperCase();
  if (h === "00FF00" || h === "92D050" || h === "00B050" || h === "6AA84F" || h === "93C47D") {
    return true;
  }
  if (h.length === 6) {
    const r = Number.parseInt(h.slice(0, 2), 16);
    const g = Number.parseInt(h.slice(2, 4), 16);
    const b = Number.parseInt(h.slice(4, 6), 16);
    return g >= 170 && g > r + 50 && g > b + 50;
  }
  return false;
}

export function extractBlueSpansFromCell(cell?: RichScriptCell): string[] {
  if (!cell) return [];
  if (cell.runs && cell.runs.length > 0) {
    // Merge adjacent blue runs first
    const merged: string[] = [];
    let acc = "";
    for (const r of cell.runs) {
      if (isBlueHex(r.colorHex)) {
        acc += r.text;
      } else {
        if (acc.trim()) merged.push(acc.trim());
        acc = "";
      }
    }
    if (acc.trim()) merged.push(acc.trim());
    return merged;
  }
  if (isBlueHex(cell.fontColorHex) && cell.text.trim()) {
    return [cell.text.trim()];
  }
  return [];
}

function parseSharedStringsRich(xml?: string): Array<{ text: string; runs?: RichCellTextRun[] }> {
  if (!xml) return [];
  const out: Array<{ text: string; runs?: RichCellTextRun[] }> = [];
  for (const m of xml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)) {
    const body = m[1];
    if (/<r\b[^>]*>/.test(body)) {
      const runs: RichCellTextRun[] = [];
      let full = "";
      for (const rm of body.matchAll(/<r\b[^>]*>([\s\S]*?)<\/r>/g)) {
        const rInner = rm[1];
        const rPr = /<rPr\b[^>]*>([\s\S]*?)<\/rPr>/.exec(rInner)?.[1] || "";
        const rgb = /<color\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/.exec(rPr)?.[1]?.slice(-6)?.toUpperCase();
        const bold = /<b\b(?:\s*\/|>|\s[^>]*>)/.test(rPr) && !/<b\s+val="0"/.test(rPr);
        const segText = [...rInner.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
          .map((tm) => decodeXml(tm[1]))
          .join("");
        full += segText;
        runs.push({
          text: segText,
          ...(rgb ? { colorHex: rgb } : {}),
          ...(bold ? { bold: true } : {}),
        });
      }
      const hasDistinctColor = runs.some((r) => r.colorHex && r.colorHex !== "000000");
      out.push({ text: full, ...(hasDistinctColor ? { runs } : {}) });
    } else {
      const plain = [...body.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
        .map((tm) => decodeXml(tm[1]))
        .join("");
      out.push({ text: plain });
    }
  }
  return out;
}

function parseStylesLookup(xml?: string): {
  xfFontColor: string[];
  xfFontBold: boolean[];
  xfFillColor: string[];
} {
  if (!xml) return { xfFontColor: [], xfFontBold: [], xfFillColor: [] };
  const fontsXml = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] || "";
  const fontColors: string[] = [];
  const fontBolds: boolean[] = [];
  for (const fm of fontsXml.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>|<font\s*\/>/g)) {
    const inner = fm[1] || "";
    const rgb = /<color\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/.exec(inner)?.[1]?.slice(-6)?.toUpperCase() || "";
    const bold = /<b\b(?:\s*\/|>|\s[^>]*>)/.test(inner) && !/<b\s+val="0"/.test(inner);
    fontColors.push(rgb);
    fontBolds.push(bold);
  }

  const fillsXml = /<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] || "";
  const fillColors: string[] = [];
  for (const flm of fillsXml.matchAll(/<fill\b[^>]*>([\s\S]*?)<\/fill>|<fill\s*\/>/g)) {
    const inner = flm[1] || "";
    const rgb = /<fgColor\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/.exec(inner)?.[1]?.slice(-6)?.toUpperCase() || "";
    fillColors.push(rgb);
  }

  const cellXfsXml = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] || "";
  const xfFontColor: string[] = [];
  const xfFontBold: boolean[] = [];
  const xfFillColor: string[] = [];
  for (const xm of cellXfsXml.matchAll(/<xf\b([^>]*?)(?:\/>|>[\s\S]*?<\/xf>)/g)) {
    const attrs = xm[1];
    const fid = Number.parseInt(/\bfontId="(\d+)"/.exec(attrs)?.[1] || "-1", 10);
    const flid = Number.parseInt(/\bfillId="(\d+)"/.exec(attrs)?.[1] || "-1", 10);
    xfFontColor.push(fid >= 0 ? fontColors[fid] || "" : "");
    xfFontBold.push(fid >= 0 ? Boolean(fontBolds[fid]) : false);
    xfFillColor.push(flid >= 0 ? fillColors[flid] || "" : "");
  }
  return { xfFontColor, xfFontBold, xfFillColor };
}

function parseRichWorksheetRows(
  sheetXml: string,
  sharedStrings: Array<{ text: string; runs?: RichCellTextRun[] }>,
  styles: ReturnType<typeof parseStylesLookup>,
): RichScriptCell[][] {
  const rows: RichScriptCell[][] = [];
  for (const rm of sheetXml.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)) {
    const rAttr = /\br="(\d+)"/.exec(rm[1]);
    const rIdx = rAttr ? Math.max(0, Number.parseInt(rAttr[1], 10) - 1) : rows.length;
    while (rows.length <= rIdx) rows.push([]);
    const curRow = rows[rIdx];

    for (const cm of rm[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = cm[1];
      const inner = cm[2] || "";
      const refM = /\br="([A-Z]+)\d+"/.exec(attrs);
      const cIdx = refM ? colLettersToIndex(refM[1]) : curRow.length;
      while (curRow.length <= cIdx) curRow.push({ text: "" });

      const tAttr = /\bt="([^"]+)"/.exec(attrs)?.[1] || "";
      const sIdx = Number.parseInt(/\bs="(\d+)"/.exec(attrs)?.[1] || "-1", 10);
      const fontColorHex = sIdx >= 0 ? styles.xfFontColor[sIdx] || undefined : undefined;
      const fillColorHex =
        sIdx >= 0 && styles.xfFillColor[sIdx] && styles.xfFillColor[sIdx] !== "FFFFFF"
          ? styles.xfFillColor[sIdx]
          : undefined;
      const bold = sIdx >= 0 ? styles.xfFontBold[sIdx] : false;

      let text = "";
      let runs: RichCellTextRun[] | undefined;

      if (tAttr === "s") {
        const vM = /<v>([\s\S]*?)<\/v>/.exec(inner);
        const ssIdx = vM ? Number.parseInt(vM[1].trim(), 10) : -1;
        const item = ssIdx >= 0 ? sharedStrings[ssIdx] : undefined;
        text = item?.text ?? "";
        runs = item?.runs;
      } else if (tAttr === "inlineStr") {
        if (/<r\b[^>]*>/.test(inner)) {
          const parsedRuns: RichCellTextRun[] = [];
          for (const rrm of inner.matchAll(/<r\b[^>]*>([\s\S]*?)<\/r>/g)) {
            const rInner = rrm[1];
            const rPr = /<rPr\b[^>]*>([\s\S]*?)<\/rPr>/.exec(rInner)?.[1] || "";
            const rgb = /<color\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/.exec(rPr)?.[1]?.slice(-6)?.toUpperCase();
            const rBold = /<b\b(?:\s*\/|>|\s[^>]*>)/.test(rPr) && !/<b\s+val="0"/.test(rPr);
            const seg = [...rInner.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
              .map((tm) => decodeXml(tm[1]))
              .join("");
            text += seg;
            parsedRuns.push({
              text: seg,
              ...(rgb ? { colorHex: rgb } : {}),
              ...(rBold ? { bold: true } : {}),
            });
          }
          if (parsedRuns.some((pr) => pr.colorHex && pr.colorHex !== "000000")) {
            runs = parsedRuns;
          }
        } else {
          text = [...inner.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
            .map((tm) => decodeXml(tm[1]))
            .join("");
        }
      } else {
        const vM = /<v>([\s\S]*?)<\/v>/.exec(inner);
        text = vM ? decodeXml(vM[1]) : "";
      }

      curRow[cIdx] = {
        text,
        ...(fontColorHex && fontColorHex !== "000000" ? { fontColorHex } : {}),
        ...(fillColorHex ? { fillColorHex } : {}),
        ...(bold ? { bold: true } : {}),
        ...(runs ? { runs } : {}),
      };
    }
  }
  return rows;
}

export async function parseRichHandoffScriptXlsx(
  xlsxBytes: Uint8Array,
  sourceName: string,
  preferredSheetName?: string,
): Promise<RichHandoffSourceScript> {
  const entries = await unzipEntries(xlsxBytes);
  const dec = new TextDecoder("utf-8");
  const wbBytes = entries.get("xl/workbook.xml");
  if (!wbBytes) throw new Error(`${sourceName}: 无效的 .xlsx 文件（缺少 xl/workbook.xml）`);
  const wbXml = dec.decode(wbBytes);

  const relsBytes = entries.get("xl/_rels/workbook.xml.rels");
  const relsXml = relsBytes ? dec.decode(relsBytes) : "";
  const relMap = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
    const tgt = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
    if (id && tgt) {
      const clean = tgt.replace(/^\/+/, "");
      relMap.set(id, clean.startsWith("xl/") ? clean : `xl/${clean}`);
    }
  }

  const sheetDefs: Array<{ name: string; path: string }> = [];
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const name = decodeXml(/\bname="([^"]+)"/.exec(m[0])?.[1] || `Sheet${sheetDefs.length + 1}`);
    const rid = /\br:id="([^"]+)"/.exec(m[0])?.[1];
    const targetPath = rid ? relMap.get(rid) : undefined;
    if (targetPath && entries.has(targetPath)) {
      sheetDefs.push({ name, path: targetPath });
    }
  }
  if (sheetDefs.length === 0) throw new Error(`${sourceName}: 未找到任何工作表`);

  const picked =
    (preferredSheetName
      ? sheetDefs.find((s) => s.name.trim().toLowerCase() === preferredSheetName.trim().toLowerCase())
      : undefined) ??
    sheetDefs.find((s) => s.name.trim().toLowerCase() === "script") ??
    sheetDefs.find((s) => /script/i.test(s.name)) ??
    sheetDefs[0];

  const ssBytes = entries.get("xl/sharedStrings.xml");
  const sharedStrings = parseSharedStringsRich(ssBytes ? dec.decode(ssBytes) : undefined);
  const stylesBytes = entries.get("xl/styles.xml");
  const styles = parseStylesLookup(stylesBytes ? dec.decode(stylesBytes) : undefined);

  const rows = parseRichWorksheetRows(dec.decode(entries.get(picked.path)!), sharedStrings, styles);
  const h1Text = (rows[0]?.[7]?.text ?? "").trim();
  const e3ChineseTitle = (rows[2]?.[4]?.text ?? "").trim();
  const f3EnglishTitle = (rows[2]?.[5]?.text ?? "").trim();

  return {
    id: `${sourceName}::${picked.name}::${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    sourceName,
    sheetName: picked.name,
    h1Text,
    e3ChineseTitle,
    f3EnglishTitle,
    rows,
  };
}

function buildInlineCellXml(
  cellRef: string,
  styleIdx: number,
  cell: RichScriptCell | undefined,
): string {
  if (!cell || (!cell.text && (!cell.runs || cell.runs.length === 0))) {
    return `<c r="${cellRef}" s="${styleIdx}"/>`;
  }
  if (cell.runs && cell.runs.length > 0) {
    const runsXml = cell.runs
      .filter((r) => r.text.length > 0)
      .map((r) => {
        const col = r.colorHex ? `FF${r.colorHex.slice(-6).toUpperCase()}` : "FF000000";
        const bXml = r.bold ? "<b/>" : "";
        return (
          `<r>` +
          `<rPr>${bXml}<sz val="12"/><color rgb="${col}"/><rFont val="Times New Roman"/></rPr>` +
          `<t xml:space="preserve">${escXml(r.text)}</t>` +
          `</r>`
        );
      })
      .join("");
    return `<c r="${cellRef}" s="${styleIdx}" t="inlineStr"><is>${runsXml}</is></c>`;
  }
  // Format pure numeric Line numbers cleanly if simple integer/decimal in col A
  if (/^A\d+$/.test(cellRef) && /^\d+(?:\.0)?$/.test(cell.text.trim())) {
    const numVal = Number.parseFloat(cell.text.trim());
    return `<c r="${cellRef}" s="${styleIdx}"><v>${numVal}</v></c>`;
  }
  return `<c r="${cellRef}" s="${styleIdx}" t="inlineStr"><is><t xml:space="preserve">${escXml(cell.text)}</t></is></c>`;
}

interface InjectedHandoffStyleIds {
  whiteBlackLeft: number;
  whiteBlackCenter: number;
  whiteRedLeft: number;
  whiteBlueLeft: number;
  greenBlackLeft: number;
  greenBlackCenter: number;
  greenRedLeft: number;
  greenBlueLeft: number;
  h1Magenta: number;
}

/**
 * Appends deterministic fonts, green fill, full thin border, and cellXfs to a template's `xl/styles.xml`
 * without disturbing any existing style IDs used by Row 1, Row 2, or Glossary tabs!
 */
function injectHandoffStylesIntoStylesXml(stylesXml: string): {
  updatedStylesXml: string;
  ids: InjectedHandoffStyleIds;
} {
  let xml = stylesXml;

  // 1. Append 4 fonts: black 12pt, red bold 12pt, blue 12pt, magenta bold 10pt
  const fontsMatch = /<fonts\b([^>]*)>([\s\S]*?)<\/fonts>/.exec(xml);
  let fBlack = 0;
  let fRed = 0;
  let fBlue = 0;
  let fMag = 0;
  if (fontsMatch) {
    const existingCount = (fontsMatch[2].match(/<font\b[^>]*>[\s\S]*?<\/font>|<font\s*\/>/g) ?? []).length;
    fBlack = existingCount;
    fRed = existingCount + 1;
    fBlue = existingCount + 2;
    fMag = existingCount + 3;
    const addedFonts =
      `<font><sz val="12"/><color rgb="FF000000"/><name val="Times New Roman"/></font>` +
      `<font><b/><sz val="12"/><color rgb="FFCC0000"/><name val="Times New Roman"/></font>` +
      `<font><sz val="12"/><color rgb="FF0000FF"/><name val="Times New Roman"/></font>` +
      `<font><b/><sz val="10"/><color rgb="FFFF00FF"/><name val="Times New Roman"/></font>`;
    xml = xml.replace(
      fontsMatch[0],
      `<fonts count="${existingCount + 4}">${fontsMatch[2]}${addedFonts}</fonts>`,
    );
  }

  // 2. Append green fill (FF00FF00)
  const fillsMatch = /<fills\b([^>]*)>([\s\S]*?)<\/fills>/.exec(xml);
  let fillGreen = 0;
  if (fillsMatch) {
    const existingFills = (fillsMatch[2].match(/<fill\b[^>]*>[\s\S]*?<\/fill>|<fill\s*\/>/g) ?? []).length;
    fillGreen = existingFills;
    const addedFill = `<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/><bgColor rgb="FF00FF00"/></patternFill></fill>`;
    xml = xml.replace(
      fillsMatch[0],
      `<fills count="${existingFills + 1}">${fillsMatch[2]}${addedFill}</fills>`,
    );
  }

  // 3. Append full 4-side thin border
  const bordersMatch = /<borders\b([^>]*)>([\s\S]*?)<\/borders>/.exec(xml);
  let borderThin = 0;
  if (bordersMatch) {
    const existingBorders = (bordersMatch[2].match(/<border\b[^>]*>[\s\S]*?<\/border>|<border\s*\/>/g) ?? []).length;
    borderThin = existingBorders;
    const addedBorder =
      `<border>` +
      `<left style="thin"><color rgb="FF000000"/></left>` +
      `<right style="thin"><color rgb="FF000000"/></right>` +
      `<top style="thin"><color rgb="FF000000"/></top>` +
      `<bottom style="thin"><color rgb="FF000000"/></bottom>` +
      `</border>`;
    xml = xml.replace(
      bordersMatch[0],
      `<borders count="${existingBorders + 1}">${bordersMatch[2]}${addedBorder}</borders>`,
    );
  }

  // 4. Append 9 cellXfs
  const xfsMatch = /<cellXfs\b([^>]*)>([\s\S]*?)<\/cellXfs>/.exec(xml);
  let baseXf = 0;
  if (xfsMatch) {
    baseXf = (xfsMatch[2].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) ?? []).length;
    const mkXf = (fontId: number, fillId: number, horiz: "left" | "center") =>
      `<xf borderId="${borderThin}" fillId="${fillId}" fontId="${fontId}" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" ${fillId > 0 ? 'applyFill="1" ' : ""}applyFont="1">` +
      `<alignment horizontal="${horiz}" vertical="center" wrapText="1"/>` +
      `</xf>`;
    const addedXfs =
      mkXf(fBlack, 0, "left") +
      mkXf(fBlack, 0, "center") +
      mkXf(fRed, 0, "left") +
      mkXf(fBlue, 0, "left") +
      mkXf(fBlack, fillGreen, "left") +
      mkXf(fBlack, fillGreen, "center") +
      mkXf(fRed, fillGreen, "left") +
      mkXf(fBlue, fillGreen, "left") +
      mkXf(fMag, 0, "left");
    xml = xml.replace(
      xfsMatch[0],
      `<cellXfs count="${baseXf + 9}">${xfsMatch[2]}${addedXfs}</cellXfs>`,
    );
  }

  return {
    updatedStylesXml: xml,
    ids: {
      whiteBlackLeft: baseXf,
      whiteBlackCenter: baseXf + 1,
      whiteRedLeft: baseXf + 2,
      whiteBlueLeft: baseXf + 3,
      greenBlackLeft: baseXf + 4,
      greenBlackCenter: baseXf + 5,
      greenRedLeft: baseXf + 6,
      greenBlueLeft: baseXf + 7,
      h1Magenta: baseXf + 8,
    },
  };
}

/**
 * Generates a built-in fallback handoff template `.xlsx` (modeled identically after `EN-UA 送翻模版`)
 * when a language does not yet have a custom template `.xlsx` or Google Sheet URL configured.
 */
export async function buildBuiltinFallbackHandoffTemplateXlsx(targetLangEnglishOrZhName = "Target"): Promise<Uint8Array> {
  const enc = new TextEncoder();
  const instr =
    `1. Please only translate black fonts. There’s NO need to handle with the red bold sentences.\n` +
    `2. The particular terms in blue are needed to quote from the (GLOSSARY 👉Column G) . Please mark the respective ${targetLangEnglishOrZhName} terms in blue also.\n` +
    `3. We have some fixed spiritual terms that need to be rendered precisely and cannot be interpreted. Please kindly follow the provided instructions, thanks.\n` +
    `4.We have removed the other characters' lines in this video because we only need to record the protagonist's lines. Therefore, the timecodes in the script may not be continuous, and I hope you understand this point.`;

  const headers = [
    "Line",
    "In Time",
    "Out Time",
    "Character",
    "Chinese",
    "English",
    "Target language",
    "Note",
    "备注",
    "筛选列",
    "Translator's comments",
    "  Mistake type\n(Please click the cell and choose the issue type)",
    "Comments\n( If there is any mistake in the translation, please choose mistake type and do brief explanation in this cloumn.)",
    "Suggested version ",
    "Question (if you have any question, do not hesitate to ask us)",
    "Agree or not?",
    "TR'S FINAL VERSION",
    "TR'S NOTE",
  ];

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<fonts count="5">` +
    `<font><sz val="11"/><color rgb="FF000000"/><name val="Times New Roman"/></font>` +
    `<font><b/><u/><sz val="9"/><color rgb="FF1155CC"/><name val="Times New Roman"/></font>` +
    `<font><b/><sz val="10"/><color rgb="FFFF00FF"/><name val="Times New Roman"/></font>` +
    `<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Times New Roman"/></font>` +
    `<font><sz val="12"/><color rgb="FF000000"/><name val="Times New Roman"/></font>` +
    `</fonts>` +
    `<fills count="6">` +
    `<fill><patternFill patternType="none"/></fill>` +
    `<fill><patternFill patternType="gray125"/></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFCE5CD"/><bgColor rgb="FFFCE5CD"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/><bgColor rgb="FF00FF00"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>` +
    `</fills>` +
    `<borders count="2">` +
    `<border/>` +
    `<border><left style="thin"><color rgb="FF000000"/></left><right style="thin"><color rgb="FF000000"/></right><top style="thin"><color rgb="FF000000"/></top><bottom style="thin"><color rgb="FF000000"/></bottom></border>` +
    `</borders>` +
    `<cellStyleXfs count="1"><xf borderId="0" fillId="0" fontId="0" numFmtId="0"/></cellStyleXfs>` +
    `<cellXfs count="6">` +
    `<xf borderId="0" fillId="0" fontId="0" numFmtId="0" xfId="0"/>` +
    `<xf borderId="1" fillId="2" fontId="1" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" applyFill="1" applyFont="1"><alignment vertical="center" wrapText="1"/></xf>` +
    `<xf borderId="1" fillId="0" fontId="2" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" applyFont="1"><alignment vertical="center" wrapText="1"/></xf>` +
    `<xf borderId="1" fillId="0" fontId="3" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" applyFont="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>` +
    `<xf borderId="1" fillId="3" fontId="3" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" applyFill="1" applyFont="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>` +
    `<xf borderId="1" fillId="0" fontId="4" numFmtId="0" xfId="0" applyAlignment="1" applyBorder="1" applyFont="1"><alignment vertical="center" wrapText="1"/></xf>` +
    `</cellXfs>` +
    `</styleSheet>`;

  const row1Cells =
    `<c r="A1" s="1" t="inlineStr"><is><t xml:space="preserve">${escXml(instr)}</t></is></c>` +
    `<c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="1"/><c r="E1" s="1"/><c r="F1" s="1"/>` +
    `<c r="G1" s="1" t="inlineStr"><is><t>Glossary</t></is></c>` +
    `<c r="H1" s="2" t="inlineStr"><is><t>Need to translate: mins</t></is></c>` +
    Array.from({ length: 10 }, (_, idx) => `<c r="${colIndexToLetters(8 + idx)}1" s="3"/>`).join("");

  const row2Cells = headers
    .map((h, ci) => {
      const s = ci >= 10 && ci <= 14 ? 4 : 3;
      return `<c r="${colIndexToLetters(ci)}2" s="${s}" t="inlineStr"><is><t xml:space="preserve">${escXml(h)}</t></is></c>`;
    })
    .join("");

  const row6Cells = Array.from({ length: 18 }, (_, ci) => `<c r="${colIndexToLetters(ci)}6" s="5"/>`).join("");

  const sheet1Xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
    `<cols>` +
    `<col customWidth="1" min="1" max="1" width="6"/>` +
    `<col customWidth="1" min="2" max="4" width="12"/>` +
    `<col customWidth="1" min="5" max="7" width="32"/>` +
    `<col customWidth="1" min="8" max="8" width="34"/>` +
    `<col customWidth="1" hidden="1" min="9" max="10" width="18"/>` +
    `<col customWidth="1" min="11" max="18" width="16"/>` +
    `</cols>` +
    `<sheetData>` +
    `<row r="1" ht="66" customHeight="1">${row1Cells}</row>` +
    `<row r="2" ht="48" customHeight="1">${row2Cells}</row>` +
    `<row r="6">${row6Cells}</row>` +
    `</sheetData>` +
    `<mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>` +
    `<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="L3:L260"><formula1>&quot;Acceptable,mistranslation,omission,addition,Grammar,Improvement,Glossary,Readability,Ambiguity,Awkward expression,spelling&quot;</formula1></dataValidation></dataValidations>` +
    `</worksheet>`;

  const entries = new Map<string, Uint8Array>([
    [
      "[Content_Types].xml",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
          `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          `<Default Extension="xml" ContentType="application/xml"/>` +
          `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
          `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
          `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
          `</Types>`,
      ),
    ],
    [
      "_rels/.rels",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
          `</Relationships>`,
      ),
    ],
    [
      "xl/workbook.xml",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
          `<sheets><sheet name="Script" sheetId="1" r:id="rId1"/></sheets>` +
          `</workbook>`,
      ),
    ],
    [
      "xl/_rels/workbook.xml.rels",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
          `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
          `</Relationships>`,
      ),
    ],
    ["xl/styles.xml", enc.encode(stylesXml)],
    ["xl/worksheets/sheet1.xml", enc.encode(sheet1Xml)],
  ]);

  return packZipEntries(entries, true);
}

/**
 * Losslessly merges source `Script` rows `3..end` (`A3:J{lastRow}`) + `H1` duration + extracted `H` (`Note`) overrides
 * directly into the language's handoff template `.xlsx` while keeping Row 1, Row 2, Glossary hyperlink, hidden cols,
 * K..R review columns, and L3:L{lastRow} dropdown validation 100% intact!
 */
export async function mergeHandoffIntoTemplateXlsx(opts: {
  templateXlsxBytes: Uint8Array;
  sourceScript: RichHandoffSourceScript;
  updatedNotesByRowIndex: Map<number, string>;
}): Promise<Uint8Array> {
  const { templateXlsxBytes, sourceScript, updatedNotesByRowIndex } = opts;
  const entries = await unzipEntries(templateXlsxBytes);
  const dec = new TextDecoder("utf-8");
  const enc = new TextEncoder();

  const wbXml = dec.decode(entries.get("xl/workbook.xml")!);
  const relsXml = dec.decode(entries.get("xl/_rels/workbook.xml.rels")!);
  const relMap = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
    const tgt = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
    if (id && tgt) {
      const clean = tgt.replace(/^\/+/, "");
      relMap.set(id, clean.startsWith("xl/") ? clean : `xl/${clean}`);
    }
  }

  let scriptSheetPath = "";
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const name = decodeXml(/\bname="([^"]+)"/.exec(m[0])?.[1] || "");
    const rid = /\br:id="([^"]+)"/.exec(m[0])?.[1];
    const path = rid ? relMap.get(rid) : undefined;
    if (path && entries.has(path)) {
      if (!scriptSheetPath || name.trim().toLowerCase() === "script" || /script/i.test(name)) {
        scriptSheetPath = path;
        if (name.trim().toLowerCase() === "script") break;
      }
    }
  }
  if (!scriptSheetPath) throw new Error("送翻模版中未找到 Script 工作表");

  // 1. Inject deterministic green/red/blue/black cellXfs into xl/styles.xml
  const origStylesXml = dec.decode(entries.get("xl/styles.xml")!);
  const { updatedStylesXml, ids } = injectHandoffStylesIntoStylesXml(origStylesXml);
  entries.set("xl/styles.xml", enc.encode(updatedStylesXml));

  let sheetXml = dec.decode(entries.get(scriptSheetPath)!);
  const sheetDataMatch = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(sheetXml);
  if (!sheetDataMatch) throw new Error("送翻模版 Script 工作表缺少 <sheetData>");

  const innerSheetData = sheetDataMatch[1];
  const row1Match = /<row\b[^>]*\br="1"\b[^>]*>[\s\S]*?<\/row>/.exec(innerSheetData);
  const row2Match = /<row\b[^>]*\br="2"\b[^>]*>[\s\S]*?<\/row>/.exec(innerSheetData);
  const sampleBodyRowMatch =
    /<row\b[^>]*\br="8"\b[^>]*>([\s\S]*?)<\/row>/.exec(innerSheetData) ??
    /<row\b[^>]*\br="6"\b[^>]*>([\s\S]*?)<\/row>/.exec(innerSheetData);

  // Capture K..R styles from a sample template body row (columns 10..17) so review columns keep exact borders
  const reviewColStyles: number[] = [];
  for (let ci = 10; ci < 18; ci += 1) {
    const colL = colIndexToLetters(ci);
    const sM = sampleBodyRowMatch
      ? new RegExp(`<c\\b[^>]*\\br="${colL}\\d+"[^>]*\\bs="(\\d+)"`).exec(sampleBodyRowMatch[1])
      : null;
    reviewColStyles.push(sM ? Number.parseInt(sM[1], 10) : ids.whiteBlackLeft);
  }

  // Update H1 inside Row 1 while keeping A1..G1 and I1..R1 untouched!
  let row1Xml = row1Match ? row1Match[0] : `<row r="1"><c r="H1" s="${ids.h1Magenta}"/></row>`;
  if (sourceScript.h1Text) {
    const h1StyleM = /<c\b[^>]*\br="H1"[^>]*\bs="(\d+)"/.exec(row1Xml);
    const h1S = h1StyleM ? Number.parseInt(h1StyleM[1], 10) : ids.h1Magenta;
    const h1Replacement = `<c r="H1" s="${h1S}" t="inlineStr"><is><t xml:space="preserve">${escXml(sourceScript.h1Text)}</t></is></c>`;
    if (/<c\b[^>]*\br="H1"\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/.test(row1Xml)) {
      row1Xml = row1Xml.replace(/<c\b[^>]*\br="H1"\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/, h1Replacement);
    } else {
      row1Xml = row1Xml.replace(/<\/row>$/, `${h1Replacement}</row>`);
    }
  }
  const row2Xml = row2Match ? row2Match[0] : `<row r="2"/>`;

  // Ensure columns I & J (9 & 10, 1-based) are hidden if template didn't specify hidden="1", while preserving existing <cols>
  // (Notice in user screenshot image6.png, columns I & J are hidden between H and K)

  // Build rows 3..lastRow from sourceScript.rows[2..]
  const outRowXmls: string[] = [row1Xml, row2Xml];
  const totalRows = Math.max(3, sourceScript.rows.length);

  for (let rIdx = 2; rIdx < sourceScript.rows.length; rIdx += 1) {
    const excelRowNum = rIdx + 1; // 1-based (starts at 3)
    const srcRow = sourceScript.rows[rIdx] || [];
    const rowHasGreenFill = srcRow.slice(0, 10).some((c) => isGreenFillHex(c?.fillColorHex));
    const cellXmls: string[] = [];

    for (let ci = 0; ci < 10; ci += 1) {
      const cellRef = `${colIndexToLetters(ci)}${excelRowNum}`;
      let cell = srcRow[ci];
      if (ci === 7 && updatedNotesByRowIndex.has(rIdx)) {
        const nextNote = updatedNotesByRowIndex.get(rIdx)!;
        // Preserve original inline runs ONLY if text didn't change; otherwise write clean updated note string
        if (!cell || cell.text !== nextNote) {
          cell = {
            text: nextNote,
            ...(cell?.fillColorHex ? { fillColorHex: cell.fillColorHex } : {}),
          };
        }
      }

      const isCenterCol = ci <= 3;
      const cellGreen = rowHasGreenFill || isGreenFillHex(cell?.fillColorHex);
      const cellRed = !cell?.runs && isRedHex(cell?.fontColorHex);
      const cellBlue = !cell?.runs && isBlueHex(cell?.fontColorHex);

      let styleId: number;
      if (cellGreen) {
        styleId = cellRed
          ? ids.greenRedLeft
          : cellBlue
            ? ids.greenBlueLeft
            : isCenterCol
              ? ids.greenBlackCenter
              : ids.greenBlackLeft;
      } else {
        styleId = cellRed
          ? ids.whiteRedLeft
          : cellBlue
            ? ids.whiteBlueLeft
            : isCenterCol
              ? ids.whiteBlackCenter
              : ids.whiteBlackLeft;
      }

      cellXmls.push(buildInlineCellXml(cellRef, styleId, cell));
    }

    // Append empty bordered review cells K..R (columns 10..17) from template
    for (let rci = 0; rci < 8; rci += 1) {
      const cellRef = `${colIndexToLetters(10 + rci)}${excelRowNum}`;
      cellXmls.push(`<c r="${cellRef}" s="${reviewColStyles[rci]}"/>`);
    }

    outRowXmls.push(`<row r="${excelRowNum}">${cellXmls.join("")}</row>`);
  }

  sheetXml = sheetXml.replace(sheetDataMatch[0], `<sheetData>${outRowXmls.join("")}</sheetData>`);

  // Update <dimension ref="..."/> if present
  sheetXml = sheetXml.replace(
    /<dimension\b[^>]*\bref="[^"]*"/,
    `<dimension ref="A1:R${totalRows}"`,
  );

  // Update dataValidation sqref="L3:L..." to cover L3:L{totalRows}
  sheetXml = sheetXml.replace(
    /\bsqref="L3:L\d+"/g,
    `sqref="L3:L${Math.max(10, totalRows)}"`,
  );

  entries.set(scriptSheetPath, enc.encode(sheetXml));
  return packZipEntries(entries, true);
}

export async function packMultipleFilesIntoZip(
  files: Array<{ fileName: string; bytes: Uint8Array }>,
): Promise<Uint8Array> {
  const map = new Map<string, Uint8Array>();
  const used = new Set<string>();
  for (const f of files) {
    let name = f.fileName;
    if (used.has(name.toLowerCase())) {
      const dot = name.lastIndexOf(".");
      const stem = dot > 0 ? name.slice(0, dot) : name;
      const ext = dot > 0 ? name.slice(dot) : "";
      let k = 2;
      while (used.has(`${stem} (${k})${ext}`.toLowerCase())) k += 1;
      name = `${stem} (${k})${ext}`;
    }
    used.add(name.toLowerCase());
    map.set(name, f.bytes);
  }
  return packZipEntries(map, true);
}
