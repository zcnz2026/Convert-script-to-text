import { unzipEntries } from "./zip-codec";

export interface DocxRun {
  text: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  szHalfPt?: number;
  font?: string;
}

export interface DocxParagraph {
  text: string;
  runs: DocxRun[];
}

export interface DocxCell {
  text: string;
  paragraphs: DocxParagraph[];
  colors: string[];
  hasBlue: boolean;
  hasGreen: boolean;
  hasBold: boolean;
  maxSzHalfPt: number;
  minSzHalfPt: number;
  firstPPrXml?: string;
  commentIds?: number[];
}

export type DocxSegmentKind =
  | "dialogue"
  | "blue_idiom"
  | "god_words_block"
  | "citation";

export interface DocxStyledSegment {
  kind: DocxSegmentKind;
  zhText: string;
  enText?: string;
  prefixZh?: string;
  prefixEn?: string;
  bodyZh?: string;
  bodyEn?: string;
  closingZh?: string;
  closingEn?: string;
  citationZh?: string;
  citationEn?: string;
  trailingPunctZh?: string;
  trailingPunctEn?: string;
}

export interface DocxTableRow {
  rowIndex: number;
  cells: DocxCell[];
  rawXml: string;
}

export interface DocxCommentItem {
  id: number;
  author: string;
  date: string;
  text: string;
}

export interface RichDocxDocument {
  entries: Map<string, Uint8Array>;
  documentXml: string;
  commentsXml: string;
  comments: DocxCommentItem[];
  topParagraphs: string[];
  tableColumnCount: number;
  rows: DocxTableRow[];
}

export function decodeXmlEntities(s: string): string {
  return (s || "")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) =>
      String.fromCodePoint(parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_m, dec: string) =>
      String.fromCodePoint(parseInt(dec, 10)),
    )
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

export function escapeXmlText(s: string): string {
  return (s || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function isBlueColor(hex?: string): boolean {
  const c = (hex || "").trim().replace(/^#/, "").toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(c)) return false;
  if (["0000FF", "0070C0", "1155CC", "0563C1", "4A86E8", "0000CC"].includes(c)) {
    return true;
  }
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  return b >= 140 && b > r + 60 && b > g + 25;
}

export function isGreenColor(hex?: string): boolean {
  const c = (hex || "").trim().replace(/^#/, "").toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(c)) return false;
  if (["00B050", "00FF00", "38761D", "6AA84F", "008000"].includes(c)) {
    return true;
  }
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  return g >= 120 && g > r + 40 && g > b + 30;
}

export function isRedColor(hex?: string): boolean {
  const c = (hex || "").trim().replace(/^#/, "").toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(c)) return false;
  if (["FF0000", "EE0000", "CC0000", "C00000", "E06666"].includes(c)) {
    return true;
  }
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  return r >= 170 && r > g + 70 && r > b + 70;
}

function parseRun(rXml: string, defaultSzHalfPt?: number): DocxRun | null {
  const rPrMatch = /<w:rPr\b[\s\S]*?<\/w:rPr>/.exec(rXml);
  const rPr = rPrMatch ? rPrMatch[0] : "";

  const colorMatch = /<w:color\b[^>]*w:val="([^"]+)"/.exec(rPr);
  const rawColor = colorMatch ? colorMatch[1].toUpperCase() : undefined;
  const color = rawColor && rawColor !== "AUTO" && rawColor !== "000000" ? rawColor : undefined;

  const bold =
    /<w:b(?:\s+w:val="([^"]+)")?\s*\/>/.test(rPr) &&
    !/<w:b\s+w:val="(?:0|false)"\s*\/>/i.test(rPr);
  const italic =
    /<w:i(?:\s+w:val="([^"]+)")?\s*\/>/.test(rPr) &&
    !/<w:i\s+w:val="(?:0|false)"\s*\/>/i.test(rPr);

  const szMatch = /<w:sz\b[^>]*w:val="(\d+)"/.exec(rPr);
  const szHalfPt = szMatch ? Number.parseInt(szMatch[1], 10) : defaultSzHalfPt;

  const fontMatch = /<w:rFonts\b[^>]*w:ascii="([^"]+)"/.exec(rPr);
  const font = fontMatch ? fontMatch[1] : undefined;

  const withBreaks = rXml.replace(/<w:(?:br|cr)\b[^>]*\/?>/g, "\n").replace(/<w:tab\b[^>]*\/?>/g, "\t");
  const tMatches = withBreaks.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g) ?? [];
  const text = tMatches
    .map((m) => decodeXmlEntities(m.replace(/^<w:t(?:\s[^>]*)?>/, "").replace(/<\/w:t>$/, "")))
    .join("");

  if (!text) return null;
  return {
    text,
    ...(color ? { color } : {}),
    ...(bold ? { bold: true } : {}),
    ...(italic ? { italic: true } : {}),
    ...(szHalfPt ? { szHalfPt } : {}),
    ...(font ? { font } : {}),
  };
}

function parseCell(tcXml: string, defaultSzHalfPt?: number): DocxCell {
  const commentIdSet = new Set<number>();
  for (const cm of tcXml.matchAll(/<w:(?:commentRangeStart|commentReference)\b[^>]*w:id="(\d+)"/g)) {
    commentIdSet.add(Number.parseInt(cm[1], 10));
  }
  const withoutDeletions = tcXml.replace(/<w:del\b[\s\S]*?<\/w:del>/g, "");
  const pMatches = withoutDeletions.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
  const paragraphs: DocxParagraph[] = [];
  const colorSet = new Set<string>();
  let hasBlue = false;
  let hasGreen = false;
  let hasBold = false;
  let maxSz = 0;
  let minSz = 999;
  let firstPPrXml: string | undefined;

  for (const pXml of pMatches) {
    if (!firstPPrXml) {
      const pPrM = /<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(pXml);
      if (pPrM) firstPPrXml = pPrM[0];
    }
    const runs: DocxRun[] = [];
    const rMatches = pXml.match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? [];
    for (const rXml of rMatches) {
      const run = parseRun(rXml, defaultSzHalfPt);
      if (!run) continue;
      runs.push(run);
      if (run.color) {
        colorSet.add(run.color);
        if (isBlueColor(run.color)) hasBlue = true;
        if (isGreenColor(run.color)) hasGreen = true;
      }
      if (run.bold) hasBold = true;
      if (run.szHalfPt) {
        if (run.szHalfPt > maxSz) maxSz = run.szHalfPt;
        if (run.szHalfPt < minSz) minSz = run.szHalfPt;
      }
    }
    const pText = runs.map((r) => r.text).join("").trim();
    if (pText || runs.length > 0) {
      paragraphs.push({ text: pText, runs });
    }
  }

  return {
    text: paragraphs.map((p) => p.text).filter(Boolean).join("\n").trim(),
    paragraphs,
    colors: [...colorSet],
    hasBlue,
    hasGreen,
    hasBold,
    maxSzHalfPt: maxSz || 24,
    minSzHalfPt: minSz === 999 ? 24 : minSz,
    ...(firstPPrXml ? { firstPPrXml } : {}),
    ...(commentIdSet.size > 0 ? { commentIds: [...commentIdSet] } : {}),
  };
}

export function getRowCommentTexts(doc: RichDocxDocument, rowIndex: number): string[] {
  const row = doc.rows[rowIndex];
  if (!row || doc.comments.length === 0) return [];
  const ids = new Set<number>();
  for (const cell of row.cells) {
    for (const cid of cell.commentIds ?? []) ids.add(cid);
  }
  if (ids.size === 0) return [];
  return doc.comments
    .filter((c) => ids.has(c.id) && c.text.trim().length > 0)
    .map((c) => c.text.replace(/\s*\r?\n\s*/g, " ").trim());
}

export function parseCommentsXml(commentsXml: string): DocxCommentItem[] {
  if (!commentsXml) return [];
  const items: DocxCommentItem[] = [];
  const matches = commentsXml.match(/<w:comment\b[\s\S]*?<\/w:comment>/g) ?? [];
  for (const block of matches) {
    const idMatch = /\bw:id="(\d+)"/.exec(block);
    const authorMatch = /\bw:author="([^"]*)"/.exec(block);
    const dateMatch = /\bw:date="([^"]*)"/.exec(block);
    const tMatches = block.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g) ?? [];
    const text = tMatches
      .map((m) => decodeXmlEntities(m.replace(/^<w:t(?:\s[^>]*)?>/, "").replace(/<\/w:t>$/, "")))
      .join("")
      .trim();
    if (idMatch) {
      items.push({
        id: Number.parseInt(idMatch[1], 10),
        author: decodeXmlEntities(authorMatch?.[1] ?? ""),
        date: dateMatch?.[1] ?? "",
        text,
      });
    }
  }
  return items;
}

function parseDefaultSzHalfPtFromStylesXml(stylesXml: string): number | undefined {
  if (!stylesXml) return undefined;
  let sz: number | undefined;
  const docDefMatch = /<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(stylesXml);
  if (docDefMatch) {
    const m = /<w:rPrDefault>[\s\S]*?<w:sz\b[^>]*w:val="(\d+)"/.exec(docDefMatch[0]);
    if (m) sz = Number.parseInt(m[1], 10);
  }
  for (const stMatch of stylesXml.matchAll(/<w:style\b[^>]*>[\s\S]*?<\/w:style>/g)) {
    const block = stMatch[0];
    const openTag = /<w:style\b[^>]*>/.exec(block)?.[0] ?? "";
    if (/\bw:type="paragraph"/.test(openTag) && /\bw:default="(?:1|true)"/i.test(openTag)) {
      const rPrBlock = /<w:rPr\b[\s\S]*?<\/w:rPr>/.exec(block);
      const szM = rPrBlock ? /<w:sz\b[^>]*w:val="(\d+)"/.exec(rPrBlock[0]) : null;
      if (szM) sz = Number.parseInt(szM[1], 10);
      break;
    }
  }
  return sz && Number.isFinite(sz) ? sz : undefined;
}

export async function parseRichDocx(bytes: Uint8Array): Promise<RichDocxDocument> {
  const entries = await unzipEntries(bytes);
  const dec = new TextDecoder("utf-8");
  const docBytes = entries.get("word/document.xml");
  if (!docBytes) {
    throw new Error("无效的 Word 文档：缺少 word/document.xml");
  }
  const documentXml = dec.decode(docBytes);
  const stylesBytes = entries.get("word/styles.xml");
  const defaultSzHalfPt = stylesBytes
    ? parseDefaultSzHalfPtFromStylesXml(dec.decode(stylesBytes))
    : undefined;
  const commentsBytes = entries.get("word/comments.xml");
  const commentsXml = commentsBytes ? dec.decode(commentsBytes) : "";
  const comments = parseCommentsXml(commentsXml);

  const tblMatch = /<w:tbl\b[\s\S]*?<\/w:tbl>/.exec(documentXml);
  const rows: DocxTableRow[] = [];
  let tableColumnCount = 0;

  if (tblMatch) {
    const tblXml = tblMatch[0];
    const trMatches = tblXml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g) ?? [];
    for (let ri = 0; ri < trMatches.length; ri += 1) {
      const trXml = trMatches[ri];
      const tcMatches = trXml.match(/<w:tc\b[\s\S]*?<\/w:tc>/g) ?? [];
      const cells = tcMatches.map((tc) => parseCell(tc, defaultSzHalfPt));
      if (cells.length > tableColumnCount) tableColumnCount = cells.length;
      rows.push({
        rowIndex: ri,
        cells,
        rawXml: trXml,
      });
    }
  }

  // Extract top-level paragraphs outside the main table
  const withoutTable = tblMatch ? documentXml.replace(tblMatch[0], "") : documentXml;
  const topParasRaw = withoutTable.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
  const topParagraphs: string[] = [];
  for (const pXml of topParasRaw) {
    const tMatches = pXml.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g) ?? [];
    const txt = tMatches
      .map((m) => decodeXmlEntities(m.replace(/^<w:t(?:\s[^>]*)?>/, "").replace(/<\/w:t>$/, "")))
      .join("")
      .trim();
    if (txt) topParagraphs.push(txt);
  }

  return {
    entries,
    documentXml,
    commentsXml,
    comments,
    topParagraphs,
    tableColumnCount,
    rows,
  };
}

export type DocxCellSemantic =
  | "title"
  | "author"
  | "ellipsis"
  | "citation"
  | "hymn_title"
  | "hymn_lyrics"
  | "god_words"
  | "bible"
  | "mixed_god_words"
  | "speaker_heading"
  | "dialogue";

const CITATION_RE =
  /^(?:——|[（(])?\s*(?:《[^》]+》|The Word,|from The Word|Słowo,|Wypowiedzi Chrystusa|Trích từ:|Lời,|Quyển|ພຣະທຳ|Część)/i;
const BIBLE_REF_RE =
  /(?:创世记|出埃及记|利未记|民数记|申命记|约书亚记|士师记|路得记|撒母耳记|列王纪|历代志|以斯拉记|尼希米记|以斯帖记|约伯记|诗篇|箴言|传道书|雅歌|以赛亚书|耶利米书|耶利米哀歌|以西结书|但以理书|何西阿书|约珥书|阿摩司书|俄巴底亚书|约拿书|弥迦书|那鸿书|哈巴谷书|西番雅书|哈该书|撒迦利亚书|玛拉基书|马太福音|马可福音|路加福音|约翰福音|使徒行传|罗马书|哥林多前书|哥林多后书|加拉太书|以弗所书|腓立比书|歌罗西书|帖撒罗尼迦|提摩太|提多书|腓利门书|希伯来书|雅各书|彼得前书|彼得后书|约翰一书|约翰二书|约翰三书|犹大书|启示录|Genesis|Exodus|Matthew|Mark|Luke|John|Acts|Romans|Revelation|Psalms?|Proverbs|Isaiah)\s*\d+\s*:\s*\d+/i;

export function classifyDocxRow(row: DocxTableRow): DocxCellSemantic {
  const c0 = row.cells[0];
  const c1 = row.cells[1];
  const zh = c0?.text ?? "";
  const en = c1?.text ?? "";
  const trimmed = zh.trim();

  if (!trimmed && !en.trim()) return "dialogue";
  if (/^\s*🔖/u.test(trimmed) || /^\s*🔖/u.test(en)) return "speaker_heading";
  if (/^[….\s]{3,}$/.test(trimmed)) return "ellipsis";

  if (
    row.rowIndex === 0 ||
    (c0 && c0.hasBlue && c0.hasBold && c0.maxSzHalfPt >= 26 && !/[：:“"]/.test(trimmed))
  ) {
    if (row.rowIndex === 0) return "title";
  }
  if (
    row.rowIndex === 1 &&
    c0 &&
    !c0.hasBold &&
    trimmed.length <= 60 &&
    !/[。！？!?“”《》【】]/.test(trimmed) &&
    (c0.minSzHalfPt <= 22 ||
      /^(?:中国|By\s)/i.test(trimmed) ||
      /^By\s/i.test(en.trim()) ||
      trimmed.length <= 32)
  ) {
    return "author";
  }

  const c0Runs = c0 ? c0.paragraphs.flatMap((p) => p.runs) : [];
  // Ignore leading 【Speaker】 tag when checking whether the cell contains blue+bold scripture text
  const speakerPrefixLen = /^【[^】]+】/.exec(zh)?.[0]?.length ?? 0;
  let charOffset = 0;
  let hasBlackNarration = false;
  let hasBlueBoldText = false;
  for (const r of c0Runs) {
    const rStart = charOffset;
    charOffset += r.text.length;
    if (!/[\p{L}\p{N}]/u.test(r.text)) continue;
    if (!isBlueColor(r.color) && !isGreenColor(r.color)) {
      hasBlackNarration = true;
    } else if (isBlueColor(r.color) && Boolean(r.bold) && charOffset > speakerPrefixLen) {
      const afterPrefix = rStart < speakerPrefixLen ? r.text.slice(speakerPrefixLen - rStart) : r.text;
      if (/[\p{L}\p{N}]/u.test(afterPrefix)) {
        hasBlueBoldText = true;
      }
    }
  }

  // Golden invariant: any cell containing BOTH black human narration words AND blue+bold scripture words is ALWAYS mixed_god_words
  if (hasBlackNarration && hasBlueBoldText) {
    return "mixed_god_words";
  }

  if (CITATION_RE.test(trimmed) || (/^(?:——|[（(])/.test(trimmed) && trimmed.includes("《话"))) {
    return "citation";
  }
  if (/^(?:（[^）]+：\d+|\([^)]+:\d+)/.test(trimmed) || (BIBLE_REF_RE.test(trimmed) && trimmed.length < 120 && !trimmed.includes("说："))) {
    return "bible";
  }

  if (/^(?:伴唱：|\d+[　\s]+\S)/.test(trimmed) || /^(?:Chorus:|1\s|2\s|3\s)/i.test(en)) {
    return "hymn_lyrics";
  }

  const SCRIPTURE_SPEAKER_OPEN_RE =
    /(?:全能神的话说|全能神的话|全能神说|神话语说|神的话说|神的话|神说|主耶稣的话说|主耶稣说|耶和华说|经上记着说|经上说)[：:]\s*[“"«„「『]/;

  if (/^【[^】]+】/.test(trimmed)) {
    if (SCRIPTURE_SPEAKER_OPEN_RE.test(trimmed) || /《话在肉身显现》|《每日神话》/.test(trimmed)) {
      return "mixed_god_words";
    }
    if (BIBLE_REF_RE.test(trimmed) || BIBLE_REF_RE.test(en)) {
      return "bible";
    }
    return "speaker_heading";
  }

  if (SCRIPTURE_SPEAKER_OPEN_RE.test(trimmed)) {
    if (
      !hasBlackNarration &&
      /^(?:全能神的话说|全能神的话|全能神说|神话语说|神的话说|神的话|神说|主耶稣说)[：:]/.test(trimmed)
    ) {
      return "god_words";
    }
    return "mixed_god_words";
  }

  if (c0?.hasBlue && !hasBlackNarration && !/^(?:重点提要|主播导语)/.test(trimmed)) {
    if (trimmed.startsWith("“")) {
      return "god_words";
    }
    if (
      trimmed.length <= 36 &&
      !/[。！？!?，,；;：:][”"»“'’」』]?$/.test(trimmed) &&
      !/^[（(]?[一二三四五六七八九十\d]+[)）、.]/.test(trimmed) &&
      !(trimmed.endsWith("”") && !trimmed.startsWith("“"))
    ) {
      return "hymn_title";
    }
    if (c0.hasBold) {
      return "god_words";
    }
  }

  if (/(?:全能神说|神说|主耶稣说)[：:]\s*“/.test(trimmed)) {
    return "mixed_god_words";
  }
  if (BIBLE_REF_RE.test(trimmed) || BIBLE_REF_RE.test(en)) {
    return "bible";
  }
  if (/^(?:【[^】]+】|重点提要|主播导语)/.test(trimmed)) {
    return "speaker_heading";
  }

  return "dialogue";
}

interface MergedStyleSpan {
  text: string;
  blue: boolean;
  bold: boolean;
  isSmallCite: boolean;
}

function mergeCellRunsByStyle(cell: DocxCell | undefined): MergedStyleSpan[] {
  if (!cell) return [];
  const raw: MergedStyleSpan[] = [];
  for (let pi = 0; pi < cell.paragraphs.length; pi += 1) {
    if (pi > 0 && raw.length > 0) {
      raw[raw.length - 1].text += "\n";
    }
    for (const run of cell.paragraphs[pi].runs) {
      const red = isRedColor(run.color);
      const bold = Boolean(run.bold);
      // Editorial red+bold cropped initials ("V", "S", "L", "Et") & legacy red small citations belong to scripture spans
      const blue =
        isBlueColor(run.color) ||
        (red && bold) ||
        (red && !bold && run.szHalfPt !== undefined && run.szHalfPt <= 22);
      const isSmallCite = blue && !bold && run.szHalfPt !== undefined && run.szHalfPt <= 22;
      const prev = raw[raw.length - 1];
      if (prev && prev.blue === blue && prev.bold === bold && prev.isSmallCite === isSmallCite) {
        prev.text += run.text;
      } else {
        raw.push({ text: run.text, blue, bold, isSmallCite });
      }
    }
  }
  return raw;
}

function parseSpansIntoSegments(spans: MergedStyleSpan[]): DocxStyledSegment[] {
  const out: DocxStyledSegment[] = [];
  let idx = 0;

  while (idx < spans.length) {
    const cur = spans[idx];

    // Case 1: blue non-bold run followed immediately by a blue+bold run -> prefix + god_words_block
    if (
      cur.blue &&
      !cur.bold &&
      !cur.isSmallCite &&
      spans[idx + 1]?.blue &&
      spans[idx + 1]?.bold &&
      spans[idx + 1].text.trim().length > 0
    ) {
      const prefix = cur.text;
      let body = spans[idx + 1].text;
      let nextIdx = idx + 2;

      // Keep consuming embedded mid-quote citations (e.g. "…离开我去吧！”’（太7:22-23）为什么主耶稣说这话？…")
      // when the outer quote has NOT closed yet and more blue+bold body text immediately follows.
      while (
        spans[nextIdx] &&
        !spans[nextIdx].bold &&
        (spans[nextIdx].isSmallCite ||
          (spans[nextIdx].blue && !/[”"»“❞」』]/u.test(spans[nextIdx].text)) ||
          /^\s*[（(][^()（）\n]{1,180}[)）]\s*$/u.test(spans[nextIdx].text))
      ) {
        if (spans[nextIdx + 1]?.blue && spans[nextIdx + 1]?.bold && spans[nextIdx + 1].text.trim().length > 0) {
          body += spans[nextIdx].text + spans[nextIdx + 1].text;
          nextIdx += 2;
        } else if (
          spans[nextIdx].isSmallCite &&
          spans[nextIdx + 1]?.blue &&
          !spans[nextIdx + 1]?.bold &&
          /^[\s.]+$/.test(spans[nextIdx + 1].text) &&
          spans[nextIdx + 2]?.blue &&
          spans[nextIdx + 2]?.bold &&
          spans[nextIdx + 2].text.trim().length > 0
        ) {
          body += spans[nextIdx].text + spans[nextIdx + 1].text + spans[nextIdx + 2].text;
          nextIdx += 3;
        } else {
          break;
        }
      }

      let closing = "";
      let cite = "";
      let trailing = "";

      if (spans[nextIdx]?.blue && !spans[nextIdx]?.bold && !spans[nextIdx]?.isSmallCite) {
        // Do NOT swallow the opening quote of an adjacent next quote when there was no closing quote run
        if (!/^[“"«„「『]\s*$/u.test(spans[nextIdx].text)) {
          closing = spans[nextIdx].text;
          nextIdx += 1;
          const mTrailingParen = /^(\s*[（(][^()（）\n]{1,180}[)）])([\s\S]*)$/u.exec(closing);
          if (mTrailingParen) {
            body += mTrailingParen[1];
            closing = mTrailingParen[2];
            if (
              !closing &&
              spans[nextIdx]?.blue &&
              !spans[nextIdx]?.bold &&
              !spans[nextIdx]?.isSmallCite &&
              !/^[“"«„「『]\s*$/u.test(spans[nextIdx].text)
            ) {
              closing = spans[nextIdx].text;
              nextIdx += 1;
            }
          }
        }
      }
      // Skip pure-whitespace black span between closing quote and small citation (e.g. Sample 18 R7 EN `[BLK, " "]`)
      if (
        !spans[nextIdx]?.isSmallCite &&
        spans[nextIdx] &&
        !spans[nextIdx].blue &&
        !spans[nextIdx].bold &&
        /^[\s\u00A0]+$/.test(spans[nextIdx].text) &&
        spans[nextIdx + 1]?.isSmallCite
      ) {
        closing += spans[nextIdx].text;
        nextIdx += 1;
      }
      if (spans[nextIdx]?.isSmallCite) {
        cite = spans[nextIdx].text;
        nextIdx += 1;
      }
      // Consume tiny non-bold punctuation after citation (e.g., ". ") even if colored blue or black
      if (
        cite &&
        spans[nextIdx] &&
        !spans[nextIdx]?.bold &&
        !spans[nextIdx]?.isSmallCite &&
        (spans[nextIdx].blue || /^\s*\.\s*$/.test(spans[nextIdx].text)) &&
        /^[\s.,;!?]+$/.test(spans[nextIdx].text)
      ) {
        trailing = spans[nextIdx].text;
        nextIdx += 1;
      }

      out.push({
        kind: "god_words_block",
        zhText: `${prefix}${body}${closing}${cite}${trailing}`,
        prefixZh: prefix,
        bodyZh: body,
        closingZh: closing,
        ...(cite ? { citationZh: cite } : {}),
        ...(trailing ? { trailingPunctZh: trailing } : {}),
      });
      idx = nextIdx;
      continue;
    }

    // Case 2: blue+bold run directly (without leading non-bold prefix)
    if (cur.blue && cur.bold && cur.text.trim().length > 0) {
      let body = cur.text;
      let nextIdx = idx + 1;

      while (
        spans[nextIdx] &&
        !spans[nextIdx].bold &&
        (spans[nextIdx].isSmallCite ||
          (spans[nextIdx].blue && !/[”"»“❞」』]/u.test(spans[nextIdx].text)) ||
          /^\s*[（(][^()（）\n]{1,180}[)）]\s*$/u.test(spans[nextIdx].text))
      ) {
        if (spans[nextIdx + 1]?.blue && spans[nextIdx + 1]?.bold && spans[nextIdx + 1].text.trim().length > 0) {
          body += spans[nextIdx].text + spans[nextIdx + 1].text;
          nextIdx += 2;
        } else if (
          spans[nextIdx].isSmallCite &&
          spans[nextIdx + 1]?.blue &&
          !spans[nextIdx + 1]?.bold &&
          /^[\s.]+$/.test(spans[nextIdx + 1].text) &&
          spans[nextIdx + 2]?.blue &&
          spans[nextIdx + 2]?.bold &&
          spans[nextIdx + 2].text.trim().length > 0
        ) {
          body += spans[nextIdx].text + spans[nextIdx + 1].text + spans[nextIdx + 2].text;
          nextIdx += 3;
        } else {
          break;
        }
      }

      let closing = "";
      let cite = "";
      let trailing = "";

      if (spans[nextIdx]?.blue && !spans[nextIdx]?.bold && !spans[nextIdx]?.isSmallCite) {
        if (!/^[“"«„「『]\s*$/u.test(spans[nextIdx].text)) {
          closing = spans[nextIdx].text;
          nextIdx += 1;
          const mTrailingParen = /^(\s*[（(][^()（）\n]{1,180}[)）])([\s\S]*)$/u.exec(closing);
          if (mTrailingParen) {
            body += mTrailingParen[1];
            closing = mTrailingParen[2];
            if (
              !closing &&
              spans[nextIdx]?.blue &&
              !spans[nextIdx]?.bold &&
              !spans[nextIdx]?.isSmallCite &&
              !/^[“"«„「『]\s*$/u.test(spans[nextIdx].text)
            ) {
              closing = spans[nextIdx].text;
              nextIdx += 1;
            }
          }
        }
      }
      if (
        !spans[nextIdx]?.isSmallCite &&
        spans[nextIdx] &&
        !spans[nextIdx].blue &&
        !spans[nextIdx].bold &&
        /^[\s\u00A0]+$/.test(spans[nextIdx].text) &&
        spans[nextIdx + 1]?.isSmallCite
      ) {
        closing += spans[nextIdx].text;
        nextIdx += 1;
      }
      if (spans[nextIdx]?.isSmallCite) {
        cite = spans[nextIdx].text;
        nextIdx += 1;
      }
      if (
        cite &&
        spans[nextIdx] &&
        !spans[nextIdx]?.bold &&
        !spans[nextIdx]?.isSmallCite &&
        (spans[nextIdx].blue || /^\s*\.\s*$/.test(spans[nextIdx].text)) &&
        /^[\s.,;!?]+$/.test(spans[nextIdx].text)
      ) {
        trailing = spans[nextIdx].text;
        nextIdx += 1;
      }

      out.push({
        kind: "god_words_block",
        zhText: `${body}${closing}${cite}${trailing}`,
        prefixZh: "",
        bodyZh: body,
        closingZh: closing,
        ...(cite ? { citationZh: cite } : {}),
        ...(trailing ? { trailingPunctZh: trailing } : {}),
      });
      idx = nextIdx;
      continue;
    }

    // Case 3: blue small citation standalone inside cell
    if (cur.isSmallCite) {
      out.push({
        kind: "citation",
        zhText: cur.text,
        citationZh: cur.text,
      });
      idx += 1;
      continue;
    }

    // Case 4: blue non-bold phrase inside black narration (e.g., idioms "爱情至上")
    if (cur.blue && !cur.bold) {
      out.push({
        kind: "blue_idiom",
        zhText: cur.text,
      });
      idx += 1;
      continue;
    }

    // Case 5: black dialogue/narration
    out.push({
      kind: "dialogue",
      zhText: cur.text,
    });
    idx += 1;
  }

  return out;
}

export function extractCellStyledSegments(cell: DocxCell | undefined): DocxStyledSegment[] {
  return parseSpansIntoSegments(mergeCellRunsByStyle(cell));
}

export function extractStyledSegmentsFromRow(row: DocxTableRow): DocxStyledSegment[] {
  const zhSegments = parseSpansIntoSegments(mergeCellRunsByStyle(row.cells[0]));
  const enSegments = parseSpansIntoSegments(mergeCellRunsByStyle(row.cells[1]));

  const enGodBlocks = enSegments.filter((s) => s.kind === "god_words_block");

  // Reconstruct contiguous EN narration spans and per-group blue idioms between EN god_words_blocks
  const enNarrationRuns: string[] = [];
  const enBlueIdiomsByGroup: string[][] = [];
  let curEnNar = "";
  let curEnBlueIdioms: string[] = [];
  for (const s of enSegments) {
    if (s.kind === "god_words_block") {
      enNarrationRuns.push(curEnNar.trim());
      enBlueIdiomsByGroup.push(curEnBlueIdioms);
      curEnNar = "";
      curEnBlueIdioms = [];
    } else if (s.kind === "dialogue") {
      curEnNar += s.zhText;
    } else if (s.kind === "blue_idiom") {
      curEnNar += s.zhText;
      curEnBlueIdioms.push(s.zhText);
    }
  }
  enNarrationRuns.push(curEnNar.trim());
  enBlueIdiomsByGroup.push(curEnBlueIdioms);

  // Pair ZH god_words_block sequentially with EN god_words_block
  let godIdx = 0;

  for (let i = 0; i < zhSegments.length; i += 1) {
    const seg = zhSegments[i];
    const narGroupIdx = godIdx;
    if (seg.kind === "god_words_block") {
      const enG = enGodBlocks[godIdx];
      if (enG) {
        seg.enText = enG.zhText;
        seg.prefixEn = enG.prefixZh;
        seg.bodyEn = enG.bodyZh;
        seg.closingEn = enG.closingZh;
        if (enG.citationZh) seg.citationEn = enG.citationZh;
        if (enG.trailingPunctZh) seg.trailingPunctEn = enG.trailingPunctZh;
      }
      godIdx += 1;
    } else if (seg.kind === "blue_idiom") {
      const grpIdioms = enBlueIdiomsByGroup[narGroupIdx] ?? [];
      if (grpIdioms.length > 0) seg.enText = grpIdioms.join(" ");
    } else if (seg.kind === "dialogue") {
      // Only attach enNarrationRuns once per dialogue group (on first dialogue chunk before next god_words_block)
      const prev = i > 0 ? zhSegments[i - 1] : undefined;
      if (!prev || prev.kind === "god_words_block") {
        seg.enText = enNarrationRuns[narGroupIdx] ?? "";
      }
    }
  }

  return zhSegments;
}
