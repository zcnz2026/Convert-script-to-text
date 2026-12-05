import {
  type DocxRun,
  type RichDocxDocument,
  escapeXmlText,
} from "./docx-model";
import { packZipEntries } from "./zip-codec";

export interface DocxCellStyleSpec {
  runs?: DocxRun[];
  text?: string;
  isBlue?: boolean;
  isBold?: boolean;
  szHalfPt?: number;
  rtl?: boolean;
  font?: string;
  pPrXml?: string;
}

export interface DocxRowUpdate {
  rowIndex: number;
  col0?: DocxCellStyleSpec;
  col1?: DocxCellStyleSpec;
  col2?: DocxCellStyleSpec;
}

export interface DocxNewComment {
  rowIndex: number;
  colIndex: number;
  text: string;
  author?: string;
}

function buildRunXml(run: DocxRun, rtl = false, defaultFont = "Times New Roman"): string {
  const font = escapeXmlText(run.font || defaultFont);
  const sz = run.szHalfPt || 24;
  const colorXml = run.color ? `<w:color w:val="${escapeXmlText(run.color)}"/>` : "";
  const boldXml = run.bold ? "<w:b/><w:bCs/>" : "";
  const italicXml = run.italic ? "<w:i/><w:iCs/>" : "";
  const rtlXml = rtl ? "<w:rtl/>" : "";

  const lines = (run.text ?? "").split("\n");
  const contentParts: string[] = [];
  for (let i = 0; i < lines.length; i += 1) {
    if (i > 0) contentParts.push("<w:br/>");
    const seg = lines[i];
    if (seg.length > 0) {
      contentParts.push(`<w:t xml:space="preserve">${escapeXmlText(seg)}</w:t>`);
    }
  }
  if (contentParts.length === 0) {
    contentParts.push(`<w:t xml:space="preserve"></w:t>`);
  }

  return (
    `<w:r>` +
    `<w:rPr>` +
    `<w:rFonts w:ascii="${font}" w:eastAsia="${font}" w:hAnsi="${font}" w:cs="${font}"/>` +
    `${boldXml}${italicXml}<w:noProof/>${colorXml}` +
    `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>` +
    `${rtlXml}` +
    `</w:rPr>` +
    `${contentParts.join("")}` +
    `</w:r>`
  );
}

function buildParagraphXml(
  runs: DocxRun[],
  rtl = false,
  defaultFont = "Times New Roman",
  commentIds: number[] = [],
  basePPrXml?: string,
): string {
  let pPr = "";
  if (basePPrXml) {
    const inner = basePPrXml
      .replace(/^<w:pPr\b[^>]*>/, "")
      .replace(/<\/w:pPr>$/, "")
      .replace(/<w:rPr\b[\s\S]*?<\/w:rPr>/g, "");
    pPr = `<w:pPr>${inner}${rtl && !inner.includes("<w:bidi") ? "<w:bidi/>" : ""}</w:pPr>`;
  } else if (rtl) {
    pPr = `<w:pPr><w:bidi/></w:pPr>`;
  }

  const runsXml = runs.map((r) => buildRunXml(r, rtl, defaultFont)).join("");
  if (commentIds.length === 0) {
    return `<w:p>${pPr}${runsXml}</w:p>`;
  }
  const starts = commentIds.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
  const ends = commentIds
    .map(
      (id) =>
        `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
    )
    .join("");
  return `<w:p>${pPr}${starts}${runsXml}${ends}</w:p>`;
}

function buildCellXml(
  spec: DocxCellStyleSpec,
  widthDxa: number,
  commentIds: number[] = [],
  existingTcPrXml?: string,
): string {
  const rtl = Boolean(spec.rtl);
  const defaultFont = spec.font || (rtl ? "Simplified Arabic" : "Times New Roman");

  let paragraphBlocks: string[] = [];
  if (spec.runs && spec.runs.length > 0) {
    paragraphBlocks = [buildParagraphXml(spec.runs, rtl, defaultFont, commentIds, spec.pPrXml)];
  } else {
    const rawText = spec.text ?? "";
    const paras = rawText ? rawText.split(/\n/) : [""];
    paragraphBlocks = paras.map((line, idx) =>
      buildParagraphXml(
        [
          {
            text: line,
            color: spec.isBlue ? "0000FF" : undefined,
            bold: spec.isBold,
            szHalfPt: spec.szHalfPt ?? 24,
            font: defaultFont,
          },
        ],
        rtl,
        defaultFont,
        idx === 0 ? commentIds : [],
        spec.pPrXml,
      ),
    );
  }

  const tcPrXml = existingTcPrXml || `<w:tcPr><w:tcW w:w="${widthDxa}" w:type="dxa"/></w:tcPr>`;
  return `<w:tc>${tcPrXml}${paragraphBlocks.join("")}</w:tc>`;
}

function injectCommentIntoExistingCell(tcXml: string, commentIds: number[]): string {
  if (commentIds.length === 0) return tcXml;
  const pMatch = /<w:p\b[^>]*>/.exec(tcXml);
  if (!pMatch) return tcXml;
  const starts = commentIds.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
  const ends = commentIds
    .map(
      (id) =>
        `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
    )
    .join("");

  const pOpenEnd = pMatch.index + pMatch[0].length;
  const pPrMatch = /^<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(tcXml.slice(pOpenEnd));
  const insertStartPos = pOpenEnd + (pPrMatch ? pPrMatch[0].length : 0);
  const pClosePos = tcXml.indexOf("</w:p>", insertStartPos);
  if (pClosePos < 0) return tcXml;

  return (
    tcXml.slice(0, insertStartPos) +
    starts +
    tcXml.slice(insertStartPos, pClosePos) +
    ends +
    tcXml.slice(pClosePos)
  );
}

function updateCellWidth(tcXml: string, widthDxa: number): string {
  if (/<w:tcW\b[^>]*\/>/.test(tcXml)) {
    return tcXml.replace(/<w:tcW\b[^>]*\/>/, `<w:tcW w:w="${widthDxa}" w:type="dxa"/>`);
  }
  if (/<w:tcPr\b[^>]*>/.test(tcXml)) {
    return tcXml.replace(/<w:tcPr\b[^>]*>/, (m) => `${m}<w:tcW w:w="${widthDxa}" w:type="dxa"/>`);
  }
  return tcXml.replace(/<w:tc\b[^>]*>/, (m) => `${m}<w:tcPr><w:tcW w:w="${widthDxa}" w:type="dxa"/></w:tcPr>`);
}

function buildCommentEntryXml(id: number, author: string, dateIso: string, text: string): string {
  return (
    `<w:comment w:id="${id}" w:author="${escapeXmlText(author)}" w:date="${escapeXmlText(dateIso)}" w:initials="SO">` +
    `<w:p>` +
    `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:annotationRef/></w:r>` +
    `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>` +
    `</w:p>` +
    `</w:comment>`
  );
}

function ensureCommentsSupportFiles(
  entries: Map<string, Uint8Array>,
  newCommentsXmlNodes: string[],
): void {
  if (newCommentsXmlNodes.length === 0) return;
  const dec = new TextDecoder("utf-8");
  const enc = new TextEncoder();

  const existingCommentsBytes = entries.get("word/comments.xml");
  if (existingCommentsBytes) {
    const existingXml = dec.decode(existingCommentsBytes);
    let updatedXml: string;
    if (/<\/w:comments>\s*$/.test(existingXml)) {
      updatedXml = existingXml.replace(
        /<\/w:comments>\s*$/,
        `${newCommentsXmlNodes.join("")}</w:comments>`,
      );
    } else if (/<w:comments\b[^>]*\/>\s*$/.test(existingXml)) {
      updatedXml = existingXml.replace(
        /<w:comments\b([^>]*)\/>\s*$/,
        `<w:comments$1>${newCommentsXmlNodes.join("")}</w:comments>`,
      );
    } else {
      updatedXml = existingXml;
    }
    entries.set("word/comments.xml", enc.encode(updatedXml));
  } else {
    const freshCommentsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `${newCommentsXmlNodes.join("")}` +
      `</w:comments>`;
    entries.set("word/comments.xml", enc.encode(freshCommentsXml));
  }

  const ctBytes = entries.get("[Content_Types].xml");
  if (ctBytes) {
    let ctXml = dec.decode(ctBytes);
    if (!ctXml.includes("/word/comments.xml")) {
      ctXml = ctXml.replace(
        /<\/Types>\s*$/,
        `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
      );
      entries.set("[Content_Types].xml", enc.encode(ctXml));
    }
  }

  const relsBytes = entries.get("word/_rels/document.xml.rels");
  if (relsBytes) {
    let relsXml = dec.decode(relsBytes);
    if (!relsXml.includes("relationships/comments\"")) {
      const idMatches = [...relsXml.matchAll(/Id="rId(\d+)"/g)].map((m) => Number.parseInt(m[1], 10));
      const nextRid = (idMatches.length > 0 ? Math.max(...idMatches) : 0) + 1;
      relsXml = relsXml.replace(
        /<\/Relationships>\s*$/,
        `<Relationship Id="rId${nextRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>`,
      );
      entries.set("word/_rels/document.xml.rels", enc.encode(relsXml));
    }
  }
}

export async function buildUpdatedDocx(
  doc: RichDocxDocument,
  rowUpdates: DocxRowUpdate[],
  newComments: DocxNewComment[] = [],
  options: { expandTo3Columns?: boolean; dropEnglishColumn?: boolean } = {},
): Promise<Uint8Array> {
  const entries = new Map<string, Uint8Array>();
  for (const [k, v] of doc.entries.entries()) {
    entries.set(k, new Uint8Array(v));
  }

  const tblMatch = /<w:tbl\b[\s\S]*?<\/w:tbl>/.exec(doc.documentXml);
  if (!tblMatch) {
    throw new Error("Word 文档中未找到主表格");
  }

  const updateMap = new Map<number, DocxRowUpdate>();
  for (const upd of rowUpdates) {
    updateMap.set(upd.rowIndex, upd);
  }

  // Assign sequential comment IDs after existing max ID
  let nextCommentId =
    doc.comments.reduce((mx, c) => (c.id > mx ? c.id : mx), 0) + 1;
  const commentMap = new Map<string, number[]>();
  const commentNodes: string[] = [];
  const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");

  for (const nc of newComments) {
    if (!nc.text.trim()) continue;
    const cid = nextCommentId;
    nextCommentId += 1;
    const key = `${nc.rowIndex}:${nc.colIndex}`;
    const list = commentMap.get(key) ?? [];
    list.push(cid);
    commentMap.set(key, list);
    commentNodes.push(
      buildCommentEntryXml(cid, nc.author || "剧本整理工作台", nowIso, nc.text.trim()),
    );
  }

  const dropEnglish = Boolean(options.dropEnglishColumn);
  const expandTo3 =
    !dropEnglish &&
    (options.expandTo3Columns ?? (doc.tableColumnCount === 2 && rowUpdates.some((u) => u.col2 !== undefined)));

  let tblXml = tblMatch[0];

  // Determine column widths
  let colWidths = dropEnglish ? [7280, 7280] : [4850, 4850, 4850];
  const gridMatch = /<w:tblGrid\b[\s\S]*?<\/w:tblGrid>/.exec(tblXml);
  if (gridMatch) {
    const widths = [...gridMatch[0].matchAll(/<w:gridCol\b[^>]*w:w="(\d+)"/g)].map((m) =>
      Number.parseInt(m[1], 10),
    );
    const total = widths.reduce((s, w) => s + w, 0) || 14560;
    if (dropEnglish) {
      const half = Math.floor(total / 2);
      colWidths = [half, total - half];
      tblXml = tblXml.replace(
        gridMatch[0],
        `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`,
      );
    } else if (expandTo3) {
      const each = Math.floor(total / 3);
      colWidths = [each, each, total - each * 2];
      tblXml = tblXml.replace(
        gridMatch[0],
        `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`,
      );
    } else if (widths.length >= 3) {
      colWidths = widths.slice(0, 3);
    } else if (widths.length === 2) {
      colWidths = [widths[0], widths[1], widths[1]];
    }
  }

  let rowCounter = 0;
  tblXml = tblXml.replace(/<w:tr\b[\s\S]*?<\/w:tr>/g, (trXml) => {
    const ri = rowCounter;
    rowCounter += 1;
    const upd = updateMap.get(ri);
    const tcMatches = trXml.match(/<w:tc\b[\s\S]*?<\/w:tc>/g) ?? [];
    if (tcMatches.length === 0) return trXml;

    const firstTc = tcMatches[0];
    const lastTc = tcMatches[tcMatches.length - 1];
    if (!firstTc || !lastTc) return trXml;

    const firstTcPos = trXml.indexOf(firstTc);
    const lastTcEnd = trXml.lastIndexOf(lastTc) + lastTc.length;
    const trPrefix = trXml.slice(0, firstTcPos);
    const trSuffix = trXml.slice(lastTcEnd);

    const outCells: string[] = [];
    const colIndices = dropEnglish ? [0, 2] : Array.from({ length: expandTo3 ? 3 : tcMatches.length }, (_, idx) => idx);

    for (let outPos = 0; outPos < colIndices.length; outPos += 1) {
      const ci = colIndices[outPos];
      const widthDxa = colWidths[outPos] ?? 4850;
      const cids = commentMap.get(`${ri}:${ci}`) ?? [];
      const spec = ci === 0 ? upd?.col0 : ci === 1 ? upd?.col1 : ci === 2 ? upd?.col2 : undefined;

      if (spec) {
        const origCellXml = ci < tcMatches.length ? tcMatches[ci] : "";
        const origTcPr =
          !expandTo3 && !dropEnglish && origCellXml
            ? /<w:tcPr\b[\s\S]*?<\/w:tcPr>/.exec(origCellXml)?.[0]
            : undefined;
        outCells.push(buildCellXml(spec, widthDxa, cids, origTcPr));
      } else if (ci < tcMatches.length) {
        let cellXml = expandTo3 || dropEnglish ? updateCellWidth(tcMatches[ci], widthDxa) : tcMatches[ci];
        if (cids.length > 0) {
          cellXml = injectCommentIntoExistingCell(cellXml, cids);
        }
        outCells.push(cellXml);
      } else {
        outCells.push(buildCellXml({ text: "" }, widthDxa, cids));
      }
    }

    return `${trPrefix}${outCells.join("")}${trSuffix}`;
  });

  const newDocXml =
    doc.documentXml.slice(0, tblMatch.index) +
    tblXml +
    doc.documentXml.slice(tblMatch.index + tblMatch[0].length);

  const enc = new TextEncoder();
  entries.set("word/document.xml", enc.encode(newDocXml));
  ensureCommentsSupportFiles(entries, commentNodes);

  return packZipEntries(entries, true);
}
