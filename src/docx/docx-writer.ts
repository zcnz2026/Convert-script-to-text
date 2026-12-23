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
  runs?: DocxRun[];
  author?: string;
}

function buildRunXml(
  run: DocxRun,
  rtl = false,
  defaultFont = "Times New Roman",
  isDeletionText = false,
): string {
  const font = escapeXmlText(run.font || defaultFont);
  const sz = run.szHalfPt || 24;
  const colorXml = run.color ? `<w:color w:val="${escapeXmlText(run.color)}"/>` : "";
  const boldXml = run.bold ? "<w:b/><w:bCs/>" : "";
  const italicXml = run.italic ? "<w:i/><w:iCs/>" : "";
  const strikeXml = run.strike ? "<w:strike/>" : "";
  const rtlXml = rtl ? "<w:rtl/>" : "";
  const textTag = isDeletionText ? "w:delText" : "w:t";

  const lines = (run.text ?? "").split("\n");
  const contentParts: string[] = [];
  for (let i = 0; i < lines.length; i += 1) {
    if (i > 0) contentParts.push("<w:br/>");
    const seg = lines[i];
    if (seg.length > 0) {
      contentParts.push(`<${textTag} xml:space="preserve">${escapeXmlText(seg)}</${textTag}>`);
    }
  }
  if (contentParts.length === 0) {
    contentParts.push(`<${textTag} xml:space="preserve"></${textTag}>`);
  }

  return (
    `<w:r>` +
    `<w:rPr>` +
    `<w:rFonts w:ascii="${font}" w:eastAsia="${font}" w:hAnsi="${font}" w:cs="${font}"/>` +
    `${boldXml}${italicXml}${strikeXml}<w:noProof/>${colorXml}` +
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
  const normalizedTc = tcXml.replace(/<w:p(\b[^>]*)\/>/, "<w:p$1></w:p>");
  const pMatch = /<w:p\b[^>]*>/.exec(normalizedTc);
  if (!pMatch) return tcXml;
  const starts = commentIds.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
  const ends = commentIds
    .map(
      (id) =>
        `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
    )
    .join("");

  const pOpenEnd = pMatch.index + pMatch[0].length;
  const pPrMatch = /^<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(normalizedTc.slice(pOpenEnd));
  const insertStartPos = pOpenEnd + (pPrMatch ? pPrMatch[0].length : 0);
  const pClosePos = normalizedTc.indexOf("</w:p>", insertStartPos);
  if (pClosePos < 0) return tcXml;

  return (
    normalizedTc.slice(0, insertStartPos) +
    starts +
    normalizedTc.slice(insertStartPos, pClosePos) +
    ends +
    normalizedTc.slice(pClosePos)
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

function buildCommentEntryXml(
  id: number,
  author: string,
  dateIso: string,
  text: string,
  richRuns?: DocxRun[],
): string {
  const refRun = `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:annotationRef/></w:r>`;
  if (richRuns && richRuns.length > 0) {
    const bodyXml = richRuns
      .map((r) => buildRunXml({ ...r, szHalfPt: r.szHalfPt || 20 }, false, r.font || "Arial"))
      .join("");
    return (
      `<w:comment w:id="${id}" w:author="${escapeXmlText(author)}" w:date="${escapeXmlText(dateIso)}" w:initials="SO">` +
      `<w:p>${refRun}${bodyXml}</w:p>` +
      `</w:comment>`
    );
  }
  const plainXml = buildRunXml({ text, szHalfPt: 20, font: "宋体" }, false, "宋体");
  return (
    `<w:comment w:id="${id}" w:author="${escapeXmlText(author)}" w:date="${escapeXmlText(dateIso)}" w:initials="SO">` +
    `<w:p>` +
    `${refRun}` +
    `${plainXml}` +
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

export interface DocxDiffCellSpec {
  beforeText: string;
  afterSpec: DocxCellStyleSpec;
}

export interface DocxDiffRowUpdate {
  rowIndex: number;
  col0?: DocxDiffCellSpec;
  col1?: DocxDiffCellSpec;
  col2?: DocxDiffCellSpec;
}

function tokenizeForTrackChanges(s: string): string[] {
  if (!s) return [];
  return (
    s.match(
      /\s+|[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]|[\u0E00-\u0E7F]{1,4}|[\u0E80-\u0EFF]{1,4}|[\u1000-\u109F]{1,4}|[\u1780-\u17FF]{1,4}|[\p{L}\p{N}'’\-]+|[^\s]/gu,
    ) ?? []
  );
}

type DiffOp = { kind: "eq" | "del" | "ins"; text: string };

function computeBoundedLcsOps(a: string[], b: string[]): DiffOp[] {
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre += 1;
  let suf = 0;
  while (
    suf < a.length - pre &&
    suf < b.length - pre &&
    a[a.length - 1 - suf] === b[b.length - 1 - suf]
  ) {
    suf += 1;
  }

  const ops: DiffOp[] = [];
  if (pre > 0) {
    ops.push({ kind: "eq", text: a.slice(0, pre).join("") });
  }

  const midA = a.slice(pre, a.length - suf);
  const midB = b.slice(pre, b.length - suf);

  if (midA.length === 0 && midB.length > 0) {
    ops.push({ kind: "ins", text: midB.join("") });
  } else if (midB.length === 0 && midA.length > 0) {
    ops.push({ kind: "del", text: midA.join("") });
  } else if (midA.length > 0 && midB.length > 0) {
    if (midA.length * midB.length <= 360_000) {
      const m = midA.length;
      const n = midB.length;
      const dp = new Int32Array((m + 1) * (n + 1));
      const stride = n + 1;
      for (let i = m - 1; i >= 0; i -= 1) {
        for (let j = n - 1; j >= 0; j -= 1) {
          dp[i * stride + j] =
            midA[i] === midB[j]
              ? 1 + dp[(i + 1) * stride + (j + 1)]
              : Math.max(dp[(i + 1) * stride + j], dp[i * stride + (j + 1)]);
        }
      }
      let i = 0;
      let j = 0;
      while (i < m && j < n) {
        if (midA[i] === midB[j]) {
          const prev = ops[ops.length - 1];
          if (prev && prev.kind === "eq") prev.text += midA[i];
          else ops.push({ kind: "eq", text: midA[i] });
          i += 1;
          j += 1;
        } else if (dp[(i + 1) * stride + j] >= dp[i * stride + (j + 1)]) {
          const prev = ops[ops.length - 1];
          if (prev && prev.kind === "del") prev.text += midA[i];
          else ops.push({ kind: "del", text: midA[i] });
          i += 1;
        } else {
          const prev = ops[ops.length - 1];
          if (prev && prev.kind === "ins") prev.text += midB[j];
          else ops.push({ kind: "ins", text: midB[j] });
          j += 1;
        }
      }
      while (i < m) {
        const prev = ops[ops.length - 1];
        if (prev && prev.kind === "del") prev.text += midA[i];
        else ops.push({ kind: "del", text: midA[i] });
        i += 1;
      }
      while (j < n) {
        const prev = ops[ops.length - 1];
        if (prev && prev.kind === "ins") prev.text += midB[j];
        else ops.push({ kind: "ins", text: midB[j] });
        j += 1;
      }
    } else {
      // Fallback for huge full-paragraph rewrites: clean single del + ins block
      ops.push({ kind: "del", text: midA.join("") });
      ops.push({ kind: "ins", text: midB.join("") });
    }
  }

  if (suf > 0) {
    const tailText = a.slice(a.length - suf).join("");
    const prev = ops[ops.length - 1];
    if (prev && prev.kind === "eq") prev.text += tailText;
    else ops.push({ kind: "eq", text: tailText });
  }

  // Merge adjacent del/ins across single-space bridges to avoid choppy word-by-word strikethrough
  const coalesced: DiffOp[] = [];
  for (const op of ops) {
    if (!op.text) continue;
    const last = coalesced[coalesced.length - 1];
    if (last && last.kind === op.kind) {
      last.text += op.text;
    } else {
      coalesced.push({ ...op });
    }
  }
  return coalesced;
}

function sliceStyledRunsForRange(
  baseRuns: DocxRun[],
  startOffset: number,
  endOffset: number,
  fallbackStyle: Omit<DocxRun, "text">,
): DocxRun[] {
  if (endOffset <= startOffset) return [];
  if (baseRuns.length === 0) {
    return [{ ...fallbackStyle, text: "" }];
  }
  const out: DocxRun[] = [];
  let cursor = 0;
  for (const r of baseRuns) {
    const rLen = r.text.length;
    const rStart = cursor;
    const rEnd = cursor + rLen;
    cursor = rEnd;
    if (rEnd <= startOffset || rStart >= endOffset) continue;
    const subStart = Math.max(0, startOffset - rStart);
    const subEnd = Math.min(rLen, endOffset - rStart);
    const segText = r.text.slice(subStart, subEnd);
    if (!segText) continue;
    const prev = out[out.length - 1];
    if (
      prev &&
      prev.color === r.color &&
      prev.bold === r.bold &&
      prev.italic === r.italic &&
      prev.szHalfPt === r.szHalfPt &&
      prev.font === r.font
    ) {
      prev.text += segText;
    } else {
      out.push({ ...r, text: segText });
    }
  }
  return out;
}

function buildTrackChangesCellXml(
  diffSpec: DocxDiffCellSpec,
  widthDxa: number,
  commentIds: number[],
  existingTcPrXml: string | undefined,
  nextRevId: () => number,
  author: string,
  dateIso: string,
): string {
  const spec = diffSpec.afterSpec;
  const rtl = Boolean(spec.rtl);
  const defaultFont = spec.font || (rtl ? "Simplified Arabic" : "Times New Roman");
  const defaultSz = spec.szHalfPt ?? 24;
  const afterRuns: DocxRun[] =
    spec.runs && spec.runs.length > 0
      ? spec.runs
      : [
          {
            text: spec.text ?? "",
            color: spec.isBlue ? "0000FF" : undefined,
            bold: spec.isBold,
            szHalfPt: defaultSz,
            font: defaultFont,
          },
        ];
  const afterFullText = afterRuns.map((r) => r.text).join("");
  const beforeFullText = diffSpec.beforeText ?? "";

  if (beforeFullText === afterFullText) {
    return buildCellXml(spec, widthDxa, commentIds, existingTcPrXml);
  }

  const ops = computeBoundedLcsOps(
    tokenizeForTrackChanges(beforeFullText),
    tokenizeForTrackChanges(afterFullText),
  );

  const fallbackStyle: Omit<DocxRun, "text"> = {
    color: spec.isBlue ? "0000FF" : undefined,
    bold: spec.isBold,
    szHalfPt: defaultSz,
    font: defaultFont,
  };

  let newOffset = 0;
  const xmlChunks: string[] = [];
  const safeAuthor = escapeXmlText(author);
  const safeDate = escapeXmlText(dateIso);

  for (const op of ops) {
    if (op.kind === "eq") {
      const sliced = sliceStyledRunsForRange(afterRuns, newOffset, newOffset + op.text.length, fallbackStyle);
      newOffset += op.text.length;
      for (const sr of sliced) {
        xmlChunks.push(buildRunXml(sr, rtl, defaultFont, false));
      }
    } else if (op.kind === "ins") {
      const sliced = sliceStyledRunsForRange(afterRuns, newOffset, newOffset + op.text.length, fallbackStyle);
      newOffset += op.text.length;
      const runsXml =
        sliced.length > 0
          ? sliced.map((sr) => buildRunXml(sr, rtl, defaultFont, false)).join("")
          : buildRunXml({ ...fallbackStyle, text: op.text }, rtl, defaultFont, false);
      xmlChunks.push(`<w:ins w:id="${nextRevId()}" w:author="${safeAuthor}" w:date="${safeDate}">${runsXml}</w:ins>`);
    } else {
      const delRunXml = buildRunXml(
        {
          text: op.text,
          szHalfPt: defaultSz,
          font: defaultFont,
        },
        rtl,
        defaultFont,
        true,
      );
      xmlChunks.push(`<w:del w:id="${nextRevId()}" w:author="${safeAuthor}" w:date="${safeDate}">${delRunXml}</w:del>`);
    }
  }

  let pPr = "";
  if (spec.pPrXml) {
    const inner = spec.pPrXml
      .replace(/^<w:pPr\b[^>]*>/, "")
      .replace(/<\/w:pPr>$/, "")
      .replace(/<w:rPr\b[\s\S]*?<\/w:rPr>/g, "");
    pPr = `<w:pPr>${inner}${rtl && !inner.includes("<w:bidi") ? "<w:bidi/>" : ""}</w:pPr>`;
  } else if (rtl) {
    pPr = `<w:pPr><w:bidi/></w:pPr>`;
  }

  const starts = commentIds.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("");
  const ends = commentIds
    .map(
      (id) =>
        `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
    )
    .join("");
  const pXml = `<w:p>${pPr}${starts}${xmlChunks.join("")}${ends}</w:p>`;
  const tcPrXml = existingTcPrXml || `<w:tcPr><w:tcW w:w="${widthDxa}" w:type="dxa"/></w:tcPr>`;
  return `<w:tc>${tcPrXml}${pXml}</w:tc>`;
}

/**
 * Generates a native Word Track Changes (修订模式) comparison `.docx` showing `<w:del>` deletions and `<w:ins>` insertions.
 */
export async function buildTrackChangesDiffDocx(
  doc: RichDocxDocument,
  rowDiffUpdates: DocxDiffRowUpdate[],
  newComments: DocxNewComment[] = [],
  options: { expandTo3Columns?: boolean; dropEnglishColumn?: boolean; author?: string } = {},
): Promise<Uint8Array> {
  const entries = new Map<string, Uint8Array>();
  for (const [k, v] of doc.entries.entries()) {
    entries.set(k, new Uint8Array(v));
  }

  const tblMatch = /<w:tbl\b[\s\S]*?<\/w:tbl>/.exec(doc.documentXml);
  if (!tblMatch) {
    throw new Error("Word 文档中未找到主表格");
  }

  const updateMap = new Map<number, DocxDiffRowUpdate>();
  for (const upd of rowDiffUpdates) {
    updateMap.set(upd.rowIndex, upd);
  }

  let nextCommentId = doc.comments.reduce((mx, c) => (c.id > mx ? c.id : mx), 0) + 1;
  let revCounter = nextCommentId + 1000;
  const nextRevId = () => {
    revCounter += 1;
    return revCounter;
  };
  const commentMap = new Map<string, number[]>();
  const commentNodes: string[] = [];
  const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
  const author = options.author || "剧本转文章";

  for (const nc of newComments) {
    if (!nc.text.trim() && (!nc.runs || nc.runs.length === 0)) continue;
    const cid = nextCommentId;
    nextCommentId += 1;
    const key = `${nc.rowIndex}:${nc.colIndex}`;
    const list = commentMap.get(key) ?? [];
    list.push(cid);
    commentMap.set(key, list);
    commentNodes.push(
      buildCommentEntryXml(cid, nc.author || author, nowIso, nc.text.trim(), nc.runs),
    );
  }

  const dropEnglish = Boolean(options.dropEnglishColumn);
  const expandTo3 =
    !dropEnglish &&
    (options.expandTo3Columns ?? (doc.tableColumnCount === 2 && rowDiffUpdates.some((u) => u.col2 !== undefined)));

  let tblXml = tblMatch[0];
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
      const diffSpec = ci === 0 ? upd?.col0 : ci === 1 ? upd?.col1 : ci === 2 ? upd?.col2 : undefined;

      if (diffSpec) {
        const origCellXml = ci < tcMatches.length ? tcMatches[ci] : "";
        const origTcPr =
          !expandTo3 && !dropEnglish && origCellXml
            ? /<w:tcPr\b[\s\S]*?<\/w:tcPr>/.exec(origCellXml)?.[0]
            : undefined;
        outCells.push(
          buildTrackChangesCellXml(diffSpec, widthDxa, cids, origTcPr, nextRevId, author, nowIso),
        );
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
    if (!nc.text.trim() && (!nc.runs || nc.runs.length === 0)) continue;
    const cid = nextCommentId;
    nextCommentId += 1;
    const key = `${nc.rowIndex}:${nc.colIndex}`;
    const list = commentMap.get(key) ?? [];
    list.push(cid);
    commentMap.set(key, list);
    commentNodes.push(
      buildCommentEntryXml(cid, nc.author || "剧本转文章", nowIso, nc.text.trim(), nc.runs),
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

export interface StandaloneTrilingualRow {
  col0: DocxCellStyleSpec;
  col1: DocxCellStyleSpec;
  col2: DocxCellStyleSpec;
  isHeader?: boolean;
}

/**
 * Builds a clean standalone 3-column trilingual `.docx` (`中文 | 英文 | 外文`)
 * used to export the companion God's words trilingual passages manuscript (`_神话段落.docx`).
 */
export async function buildStandaloneTrilingualDocx(
  rows: StandaloneTrilingualRow[],
  opts: { colWidthsDxa?: [number, number, number] } = {},
): Promise<Uint8Array> {
  const widths = opts.colWidthsDxa ?? [4600, 4980, 4980];
  const totalW = widths[0] + widths[1] + widths[2];

  const trXmlList = rows.map((row) => {
    const hdrShd = row.isHeader
      ? `<w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"/>`
      : "";
    const mkTcPr = (w: number) =>
      `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${hdrShd}<w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar></w:tcPr>`;
    return (
      `<w:tr>` +
      buildCellXml(row.col0, widths[0], [], mkTcPr(widths[0])) +
      buildCellXml(row.col1, widths[1], [], mkTcPr(widths[1])) +
      buildCellXml(row.col2, widths[2], [], mkTcPr(widths[2])) +
      `</w:tr>`
    );
  });

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<w:body>` +
    `<w:tbl>` +
    `<w:tblPr>` +
    `<w:tblW w:w="${totalW}" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `</w:tblBorders>` +
    `</w:tblPr>` +
    `<w:tblGrid>` +
    `<w:gridCol w:w="${widths[0]}"/><w:gridCol w:w="${widths[1]}"/><w:gridCol w:w="${widths[2]}"/>` +
    `</w:tblGrid>` +
    `${trXmlList.join("")}` +
    `</w:tbl>` +
    `<w:p/>` +
    `<w:sectPr>` +
    `<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>` +
    `<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>` +
    `</w:sectPr>` +
    `</w:body>` +
    `</w:document>`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `</Types>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;

  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;

  const enc = new TextEncoder();
  const entries = new Map<string, Uint8Array>();
  entries.set("[Content_Types].xml", enc.encode(contentTypesXml));
  entries.set("_rels/.rels", enc.encode(rootRelsXml));
  entries.set("word/_rels/document.xml.rels", enc.encode(docRelsXml));
  entries.set("word/document.xml", enc.encode(documentXml));

  return packZipEntries(entries, true);
}
