import {
  buildFellowshipOutputName,
  buildMonolingualOutputName,
  cleanPartTitleNoise,
  DEFAULT_PART_MERGE_LANGUAGES,
  detectLangCodeFromCol3Script,
  detectPartLangCodeFromHint,
  extractArticleGroupKey,
  getPartMergeLangTypography,
  getPartMergeTriPrefix,
  naturalSortPartItems,
  type PartMergeLangEntry,
  parseTitleAndPart,
  type ResolvedPartMergeTypography,
  sanitizePartFilenameSegment,
  splitStemSectionAndPart,
} from "../catalog/part-merge-langs";
import {
  childElements,
  cloneXmlElement,
  disableTrackRevisionsInSettingsBytes,
  el,
  findAllDescendants,
  findFirstChild,
  getAttr,
  getCellPlainText,
  getElementDirectText,
  getParagraphPlainText,
  localTag,
  parseSafeOoxml,
  patchContentTypesBytes,
  patchDocumentRelsBytes,
  PPR_TAG_ORDER,
  RPR_TAG_ORDER,
  removeAttr,
  SECTPR_TAG_ORDER,
  sanitizeDocumentOoxmlTree,
  serializeOoxmlBytes,
  setAttr,
  setElementDirectText,
  sortElementChildrenByOrder,
  TBLPR_TAG_ORDER,
  TCPR_TAG_ORDER,
  txt,
  upsertOrderedChild,
  walkElementsWithParents,
  type XmlElement,
  type XmlNode,
} from "../docx/ooxml-tree";
import { packZipEntries, unzipEntries } from "../docx/zip-codec";

export type PartOutputMode = "single_only" | "merged_only" | "both";
export type PartQuoteMode = "auto" | "curly" | "skip";

export interface PartDocQuickMeta {
  fileName: string;
  baseTitle: string;
  partNum: number | null;
  rowCount: number;
  tableCount: number;
  col3Sample: string;
}

export interface PartInputDoc {
  id: string;
  fileName: string;
  parentDir: string;
  filePath?: string;
  getBytes: () => Promise<Uint8Array>;
  cachedMeta?: PartDocQuickMeta;
}

export interface PartMergeGeneratedFile {
  relativePath: string;
  fileName: string;
  bytes: Uint8Array;
  kind: "single_trilingual" | "merged_trilingual" | "monolingual" | "split_part";
  groupTitle: string;
  rowCount: number;
}

export interface AiCol3AlignRequestItem {
  id: number;
  enTagged: string;
  targetPlain: string;
  langCode: string;
  syncRed: boolean;
}

export type PartAiSpanAligner = (
  items: AiCol3AlignRequestItem[],
) => Promise<Map<number, string>>;

export interface PartMergePipelineOptions {
  docs: PartInputDoc[];
  outputMode: PartOutputMode;
  preserveInputOrder?: boolean;
  forceMergeByFolder?: boolean;
  langCode?: string;
  triPrefixOverride?: string;
  dateYmd?: string;
  quoteMode?: PartQuoteMode;
  exportMonolingual?: boolean;
  deleteComments?: boolean;
  enableAiCol3?: boolean;
  syncRed?: boolean;
  languages?: PartMergeLangEntry[];
  aiAlignSpans?: PartAiSpanAligner;
  onLog?: (msg: string) => void;
  onProgress?: (pct: number, stage: string) => void;
}

export interface PartMergePipelineResult {
  files: PartMergeGeneratedFile[];
  langCode: string;
  triPrefix: string;
  font: string;
  aiFailedItems: string[];
  retainedComments: string[];
}

export interface SplitByReferenceOptions {
  wholeDocs: PartInputDoc[];
  referenceDocs: PartInputDoc[];
  dateYmd?: string;
  onLog?: (msg: string) => void;
  onProgress?: (pct: number, stage: string) => void;
}

export interface SplitByReferenceResult {
  files: PartMergeGeneratedFile[];
  articleFolders: string[];
  unmatchedArticles: string[];
}

interface StyleSpan {
  start: number;
  end: number;
  blue: boolean;
  red: boolean;
  bold: boolean;
}

interface RawCommentInfo {
  id: string;
  author: string;
  date: string;
  text: string;
  xmlEl: XmlElement;
}

interface ExtractedTableComment {
  cid: string;
  rowIdx: number;
  colIdx: number;
  pIdx: number;
  author: string;
  date: string;
  text: string;
  anchorText: string;
  xmlEl: XmlElement;
}

const RTL_LANG_CODES = new Set(["AR", "HE", "FA", "UR"]);

const BOILERPLATE_SUBSTRINGS = [
  "注意事项",
  "注意：",
  "请译者",
  "译者注意",
  "翻译要求",
  "排版要求",
  "此文档",
  "请勿修改",
  "Note to translator",
  "Notes for translator",
  "Translator Note",
  "Translation instructions",
  "Please pay attention",
];

function isBoilerplateHeaderParagraph(text: string): boolean {
  const t = (text || "").trim();
  if (!t) return true;
  if (/^(?:[Pp]art|[Pp]t\.?)\s*\d+\s*$/.test(t)) return true;
  if (t.length > 260) return true;
  for (const kw of BOILERPLATE_SUBSTRINGS) {
    if (t.toLowerCase().includes(kw.toLowerCase())) return true;
  }
  return false;
}

function getFileStem(fileName: string): string {
  const base = (fileName || "").split(/[/\\]/).pop() ?? fileName;
  return base.toLowerCase().endsWith(".docx") ? base.slice(0, -5) : base;
}

function getParentFolderName(parentDir: string): string {
  const clean = (parentDir || "").replace(/[\\/]+$/, "");
  if (!clean) return "";
  const parts = clean.split(/[\\/]/);
  return parts[parts.length - 1] ?? "";
}

// ---------------- 1. Quick Archive Inspection ----------------

export async function inspectPartDocxQuick(
  bytes: Uint8Array,
  fileName: string,
): Promise<PartDocQuickMeta> {
  const entries = await unzipEntries(bytes);
  const docBytes = entries.get("word/document.xml");
  if (!docBytes) {
    throw new Error(`无效的 .docx 文档（缺少 word/document.xml）：${fileName}`);
  }
  const root = parseSafeOoxml(docBytes);
  unwrapAllSdts(root);
  acceptRevisionsAndStripHighlights(root, false);

  const body = findFirstChild(root, "body");
  const tables = body ? childElements(body, "tbl") : [];
  let rowCount = 0;
  let col3Sample = "";
  for (const tbl of tables) {
    const trs = childElements(tbl, "tr");
    rowCount += trs.length;
    if (!col3Sample) {
      for (const tr of trs.slice(0, 6)) {
        const tcs = childElements(tr, "tc");
        if (tcs.length >= 3) {
          col3Sample += `${getCellPlainText(tcs[2]).slice(0, 350)}\n`;
        }
      }
    }
  }

  let rawTitle = "";
  if (body) {
    for (const ch of body.children) {
      if (ch.kind !== "element") continue;
      if (localTag(ch.tag) === "tbl") break;
      if (localTag(ch.tag) === "p") {
        const tx = getParagraphPlainText(ch).trim();
        if (tx && !isBoilerplateHeaderParagraph(tx)) {
          rawTitle = tx;
          break;
        }
      }
    }
    if (!rawTitle && tables.length > 0) {
      const tr0 = childElements(tables[0], "tr")[0];
      if (tr0) {
        const tc0 = childElements(tr0, "tc")[0];
        if (tc0) {
          const c0 = getCellPlainText(tc0).trim();
          if (c0 && c0.length <= 120 && !/[。！？.!?]$/.test(c0)) {
            rawTitle = c0;
          }
        }
      }
    }
  }

  const parsed = rawTitle
    ? parseTitleAndPart(rawTitle, fileName)
    : (() => {
        const sp = splitStemSectionAndPart(fileName);
        return {
          baseTitle: cleanPartTitleNoise(sp.section, true) || getFileStem(fileName),
          partNum: sp.partNum,
        };
      })();

  return {
    fileName,
    baseTitle: parsed.baseTitle || cleanPartTitleNoise(getFileStem(fileName), true) || getFileStem(fileName),
    partNum: parsed.partNum,
    rowCount,
    tableCount: tables.length,
    col3Sample: col3Sample.trim(),
  };
}

// ---------------- 2. XML Pre-Cleaning: SDTs, Track Changes, NBSP, Staggered Grids ----------------

export function unwrapAllSdts(docRoot: XmlElement): number {
  let count = 0;
  let changed = true;
  while (changed) {
    changed = false;
    walkElementsWithParents(docRoot, (parent) => {
      for (let i = 0; i < parent.children.length; i += 1) {
        const ch = parent.children[i];
        if (ch.kind !== "element" || localTag(ch.tag) !== "sdt") continue;
        // Ensure innermost SDT first
        const hasNestedSdt = findAllDescendants(ch, "sdt").length > 0;
        if (hasNestedSdt) continue;

        const sdtContent = findFirstChild(ch, "sdtContent");
        const rawReplacement: XmlNode[] = sdtContent ? [...sdtContent.children] : [];
        const parentLocal = localTag(parent.tag);

        const hoisted: XmlNode[] = [];
        if (parentLocal === "body" || parentLocal === "tc") {
          let pendingRuns: XmlNode[] = [];
          const flushRuns = () => {
            if (pendingRuns.length > 0) {
              hoisted.push(el("w:p", [], pendingRuns));
              pendingRuns = [];
            }
          };
          for (const item of rawReplacement) {
            if (item.kind === "element") {
              const il = localTag(item.tag);
              if (il === "p" || il === "tbl" || il === "sectPr") {
                flushRuns();
                hoisted.push(item);
              } else {
                pendingRuns.push(item);
              }
            }
          }
          flushRuns();
        } else if (parentLocal === "p") {
          for (const item of rawReplacement) {
            if (item.kind === "element" && localTag(item.tag) === "p") {
              for (const sub of item.children) {
                if (sub.kind === "element" && localTag(sub.tag) === "pPr") continue;
                hoisted.push(sub);
              }
            } else {
              hoisted.push(item);
            }
          }
        } else {
          hoisted.push(...rawReplacement);
        }

        parent.children.splice(i, 1, ...hoisted);
        count += 1;
        changed = true;
        break;
      }
    });
  }
  return count;
}

const DROP_REVISION_TAGS = new Set([
  "del",
  "moveFrom",
  "moveFromRangeStart",
  "moveFromRangeEnd",
  "moveToRangeStart",
  "moveToRangeEnd",
  "insRangeStart",
  "insRangeEnd",
  "delRangeStart",
  "delRangeEnd",
  "customXmlInsRangeStart",
  "customXmlInsRangeEnd",
  "customXmlDelRangeStart",
  "customXmlDelRangeEnd",
  "customXmlMoveFromRangeStart",
  "customXmlMoveFromRangeEnd",
  "customXmlMoveToRangeStart",
  "customXmlMoveToRangeEnd",
  "pPrChange",
  "rPrChange",
  "tblPrChange",
  "tblPrExChange",
  "trPrChange",
  "tcPrChange",
  "sectPrChange",
  "tblGridChange",
  "numberingChange",
  "proofErr",
  "permStart",
  "permEnd",
  "lastRenderedPageBreak",
]);

const UNWRAP_REVISION_TAGS = new Set(["ins", "moveTo", "customXml", "smartTag"]);
const COMMENT_MARKER_TAGS = new Set([
  "commentRangeStart",
  "commentRangeEnd",
  "commentReference",
]);

export function acceptRevisionsAndStripHighlights(
  docRoot: XmlElement,
  stripComments = false,
): number {
  let ops = 0;
  let changed = true;
  while (changed) {
    changed = false;
    walkElementsWithParents(docRoot, (parent) => {
      const nextChildren: XmlNode[] = [];
      let localChanged = false;
      for (const ch of parent.children) {
        if (ch.kind !== "element") {
          nextChildren.push(ch);
          continue;
        }
        const lt = localTag(ch.tag);
        if (DROP_REVISION_TAGS.has(lt)) {
          ops += 1;
          localChanged = true;
          continue;
        }
        if (stripComments && COMMENT_MARKER_TAGS.has(lt)) {
          ops += 1;
          localChanged = true;
          continue;
        }
        if (UNWRAP_REVISION_TAGS.has(lt)) {
          nextChildren.push(...ch.children);
          ops += 1;
          localChanged = true;
          continue;
        }
        if (
          (lt === "highlight" || lt === "shd") &&
          ["rPr", "pPr", "tcPr", "tblPr"].includes(localTag(parent.tag))
        ) {
          ops += 1;
          localChanged = true;
          continue;
        }
        nextChildren.push(ch);
      }
      if (localChanged) {
        parent.children = nextChildren;
        changed = true;
      }
    });
  }
  return ops;
}

export function stripCommentMarkersFromTree(docRoot: XmlElement): number {
  let removed = 0;
  walkElementsWithParents(docRoot, (node) => {
    const before = node.children.length;
    node.children = node.children.filter(
      (ch) => !(ch.kind === "element" && COMMENT_MARKER_TAGS.has(localTag(ch.tag))),
    );
    removed += before - node.children.length;
    if (localTag(node.tag) === "r") {
      // Drop empty commentReference-only wrapper runs
      const hasContent = node.children.some(
        (ch) =>
          ch.kind === "element" &&
          !["rPr", "annotationRef"].includes(localTag(ch.tag)),
      );
      const hasOnlyAnnot = node.children.some(
        (ch) => ch.kind === "element" && localTag(ch.tag) === "annotationRef",
      );
      if (hasOnlyAnnot && !hasContent) {
        node.children = [];
      }
    }
  });
  walkElementsWithParents(docRoot, (node) => {
    if (localTag(node.tag) === "p") {
      node.children = node.children.filter(
        (ch) => !(ch.kind === "element" && localTag(ch.tag) === "r" && ch.children.length === 0),
      );
    }
  });
  return removed;
}

const NBSP_CHARS_RE = /[\u00a0\u202f\u2007\u2009\u200a\u2002-\u2006\u2008\u205f]/g;
const ZERO_WIDTH_RE = /[\u200b\ufeff\u2060\u00ad]/g;

export function normalizeNonbreakingSpacesInTree(root: XmlElement): number {
  let count = 0;
  for (const tNode of findAllDescendants(root)) {
    const lt = localTag(tNode.tag);
    if (lt !== "t" && lt !== "delText") continue;
    const raw = getElementDirectText(tNode);
    if (!raw) continue;
    const cleaned = raw.replace(NBSP_CHARS_RE, " ").replace(ZERO_WIDTH_RE, "");
    if (cleaned !== raw) {
      count += 1;
      setElementDirectText(tNode, cleaned);
      if (/^\s|\s$|\s{2,}/.test(cleaned)) {
        setAttr(tNode, "xml:space", "preserve");
      }
    }
  }
  return count;
}

function relocateMarkersBetweenParagraphs(fromP: XmlElement, toP: XmlElement, atStart = false): void {
  const markers: XmlElement[] = [];
  walkElementsWithParents(fromP, (node) => {
    for (const ch of node.children) {
      if (ch.kind !== "element") continue;
      const lt = localTag(ch.tag);
      if (
        COMMENT_MARKER_TAGS.has(lt) ||
        lt === "bookmarkStart" ||
        lt === "bookmarkEnd"
      ) {
        markers.push(cloneXmlElement(ch));
      }
    }
  });
  if (markers.length === 0) return;

  const wrappedNodes: XmlNode[] = markers.map((m) =>
    localTag(m.tag) === "commentReference" ? el("w:r", [], [m]) : m,
  );
  if (atStart) {
    const pPrIdx = toP.children.findIndex(
      (c) => c.kind === "element" && localTag(c.tag) === "pPr",
    );
    const insertAt = pPrIdx >= 0 ? pPrIdx + 1 : 0;
    toP.children.splice(insertAt, 0, ...wrappedNodes);
  } else {
    toP.children.push(...wrappedNodes);
  }
}

export function stripStaggeredGridPropsFromTable(tbl: XmlElement): void {
  for (const tr of childElements(tbl, "tr")) {
    // Strip tblPrEx & gridBefore/gridAfter/wBefore/wAfter on trPr
    tr.children = tr.children.filter(
      (ch) => !(ch.kind === "element" && localTag(ch.tag) === "tblPrEx"),
    );
    const trPr = findFirstChild(tr, "trPr");
    if (trPr) {
      trPr.children = trPr.children.filter(
        (ch) =>
          !(
            ch.kind === "element" &&
            ["gridBefore", "gridAfter", "wBefore", "wAfter"].includes(localTag(ch.tag))
          ),
      );
    }

    const tcs = childElements(tr, "tc");
    for (const tc of tcs) {
      const tcPr = findFirstChild(tc, "tcPr");
      if (tcPr) {
        tcPr.children = tcPr.children.filter(
          (ch) =>
            !(
              ch.kind === "element" &&
              ["gridSpan", "hMerge", "vMerge"].includes(localTag(ch.tag))
            ),
        );
      }
    }

    // Prune empty spacer cells on 4+ cell rows down to 3 logical columns
    if (tcs.length > 3) {
      const curTcs = childElements(tr, "tc");
      let idx = curTcs.length - 1;
      while (curTcs.length > 3 && idx >= 0) {
        const cand = curTcs[idx];
        const hasDrawing = findAllDescendants(cand, "drawing").length > 0;
        if (!getCellPlainText(cand).trim() && !hasDrawing) {
          const neighbor = curTcs[idx > 0 ? idx - 1 : 1];
          const neighborP = findFirstChild(neighbor, "p") ?? (() => {
            const p = el("w:p");
            neighbor.children.push(p);
            return p;
          })();
          for (const p of childElements(cand, "p")) {
            relocateMarkersBetweenParagraphs(p, neighborP, idx === 0);
          }
          tr.children = tr.children.filter((c) => c !== cand);
          curTcs.splice(idx, 1);
        }
        idx -= 1;
      }
    }

    // Ensure at least 3 cells on every row in a 3-column trilingual table
    const finalTcs = childElements(tr, "tc");
    if (finalTcs.length > 0 && finalTcs.length < 3) {
      while (childElements(tr, "tc").length < 3) {
        tr.children.push(el("w:tc", [], [el("w:p")]));
      }
    }
  }
}

// ---------------- 3. Multi-Part Internal Table Merge, Landscape A4 & Title Normalization ----------------

function isAllEmptyRow(tr: XmlElement): boolean {
  for (const tc of childElements(tr, "tc")) {
    if (getCellPlainText(tc).trim()) return false;
  }
  return true;
}

function normHeaderKey(tr: XmlElement): string {
  return childElements(tr, "tc")
    .map((tc) =>
      getCellPlainText(tc)
        .replace(/[\s\-—–_]+(?:[Pp]art|[Pp]t\.?)\s*\d+\s*$/g, "")
        .replace(/\s+/g, " ")
        .trim()
        .toLowerCase(),
    )
    .join("||");
}

function isDuplicateHeaderRowInSubsequentPart(
  candTr: XmlElement,
  seenHeaderRows: XmlElement[],
): boolean {
  if (isAllEmptyRow(candTr)) return false;
  const candKey = normHeaderKey(candTr);
  if (!candKey) return false;
  for (const seen of seenHeaderRows) {
    if (normHeaderKey(seen) === candKey) return true;
  }
  return false;
}

function appendPartRowsIntoTable(
  targetTbl: XmlElement,
  extraTbl: XmlElement,
  seenHeaderRows: XmlElement[],
  deepCopy = false,
): void {
  const extraRows = childElements(extraTbl, "tr");
  if (extraRows.length === 0) return;

  let startIdx = 0;
  while (startIdx < Math.min(3, extraRows.length)) {
    const r = extraRows[startIdx];
    if (isAllEmptyRow(r) || isDuplicateHeaderRowInSubsequentPart(r, seenHeaderRows)) {
      startIdx += 1;
    } else {
      break;
    }
  }

  // Ensure single blank separator row if target doesn't end with an empty row and next row looks like a section break,
  // or avoid consecutive double-blank rows
  const targetRows = childElements(targetTbl, "tr");
  const targetEndsEmpty =
    targetRows.length > 0 && isAllEmptyRow(targetRows[targetRows.length - 1]);

  for (let i = startIdx; i < extraRows.length; i += 1) {
    const r = extraRows[i];
    if (i === startIdx && targetEndsEmpty && isAllEmptyRow(r)) {
      continue;
    }
    targetTbl.children.push(deepCopy ? cloneXmlElement(r) : r);
  }
}

export function mergeInternalPartTablesInBody(
  docRoot: XmlElement,
  outputMode: PartOutputMode = "single_only",
): { merged: boolean; extraTablesCount: number } {
  const body = findFirstChild(docRoot, "body");
  if (!body) return { merged: false, extraTablesCount: 0 };
  const tables = childElements(body, "tbl");
  if (tables.length < 2) return { merged: false, extraTablesCount: 0 };

  // Check intermediate paragraphs between tables
  const firstTblIdx = body.children.indexOf(tables[0]);
  const lastTblIdx = body.children.indexOf(tables[tables.length - 1]);
  const betweenParas: XmlElement[] = [];
  let hasPartHeadingBetween = false;
  let allBetweenBlankOrBoilerplate = true;

  for (let i = firstTblIdx + 1; i < lastTblIdx; i += 1) {
    const node = body.children[i];
    if (node.kind !== "element" || localTag(node.tag) !== "p") continue;
    betweenParas.push(node);
    const tx = getParagraphPlainText(node).trim();
    if (!tx) continue;
    if (/(?:^|[\s\-—–_])(?:[Pp]art|[Pp]t\.?)\s*\d+\s*$/.test(tx)) {
      hasPartHeadingBetween = true;
    } else if (!isBoilerplateHeaderParagraph(tx)) {
      allBetweenBlankOrBoilerplate = false;
    }
  }

  const shouldMerge =
    hasPartHeadingBetween ||
    allBetweenBlankOrBoilerplate ||
    outputMode === "merged_only" ||
    outputMode === "both";
  if (!shouldMerge) {
    return { merged: false, extraTablesCount: 0 };
  }

  const mainTbl = tables[0];
  const p1Rows = childElements(mainTbl, "tr");
  const seenHeaders: XmlElement[] = p1Rows.slice(0, Math.min(2, p1Rows.length));

  for (const extraTbl of tables.slice(1)) {
    const extraRows = childElements(extraTbl, "tr");
    appendPartRowsIntoTable(mainTbl, extraTbl, seenHeaders, false);
    if (extraRows.length > 0) {
      seenHeaders.push(...extraRows.slice(0, Math.min(2, extraRows.length)));
    }
  }

  const dropSet = new Set<XmlElement>([...tables.slice(1), ...betweenParas]);
  body.children = body.children.filter((c) => !(c.kind === "element" && dropSet.has(c)));
  return { merged: true, extraTablesCount: tables.length - 1 };
}

export function enforceLandscapePageSetup(docRoot: XmlElement): void {
  const body = findFirstChild(docRoot, "body");
  if (!body) return;

  // Strip inner paragraph section breaks so whole document stays one continuous Landscape section
  for (const pPr of findAllDescendants(body, "pPr")) {
    pPr.children = pPr.children.filter(
      (c) => !(c.kind === "element" && localTag(c.tag) === "sectPr"),
    );
  }

  let sectPr = findFirstChild(body, "sectPr");
  if (!sectPr) {
    sectPr = el("w:sectPr");
    body.children.push(sectPr);
  }

  const pgSz = upsertOrderedChild(sectPr, "w:pgSz", SECTPR_TAG_ORDER);
  pgSz.attrs = [
    ["w:w", "16838"],
    ["w:h", "11906"],
    ["w:orient", "landscape"],
  ];

  const pgMar = upsertOrderedChild(sectPr, "w:pgMar", SECTPR_TAG_ORDER);
  pgMar.attrs = [
    ["w:top", "1134"],
    ["w:right", "1134"],
    ["w:bottom", "1134"],
    ["w:left", "1134"],
    ["w:header", "851"],
    ["w:footer", "992"],
    ["w:gutter", "0"],
  ];
  sortElementChildrenByOrder(sectPr, SECTPR_TAG_ORDER);
}

export function setCleanTopTitleParagraph(p: XmlElement, titleText: string): void {
  p.children = [];
  const pPr = el("w:pPr", [], [
    el("w:spacing", [
      ["w:before", "0"],
      ["w:after", "0"],
      ["w:line", "400"],
      ["w:lineRule", "exact"],
    ]),
    el("w:outlineLvl", [["w:val", "1"]]),
  ]);
  sortElementChildrenByOrder(pPr, PPR_TAG_ORDER);

  const rPr = el("w:rPr", [], [
    el("w:rFonts", [
      ["w:ascii", "Georgia"],
      ["w:hAnsi", "Georgia"],
      ["w:eastAsian", "宋体"],
      ["w:cs", "Georgia"],
    ]),
    el("w:b"),
    el("w:bCs"),
    el("w:color", [["w:val", "0000FF"]]),
    el("w:sz", [["w:val", "28"]]),
    el("w:szCs", [["w:val", "28"]]),
  ]);
  sortElementChildrenByOrder(rPr, RPR_TAG_ORDER);

  const tEl = el("w:t", [], [txt(titleText)]);
  if (/^\s|\s$|\s{2,}/.test(titleText)) {
    setAttr(tEl, "xml:space", "preserve");
  }
  p.children.push(pPr, el("w:r", [], [rPr, tEl]));
}

export function cleanBodyHeaderAndExtractTitle(
  docRoot: XmlElement,
  fallbackFilename: string,
  forceStripPart = false,
): { baseTitle: string; partNum: number | null; titleP: XmlElement } {
  const body = findFirstChild(docRoot, "body");
  if (!body) {
    throw new Error(`文档缺少 w:body：${fallbackFilename}`);
  }
  const tbl = findFirstChild(body, "tbl");
  const tblIdx = tbl ? body.children.indexOf(tbl) : body.children.length;

  const candidateTitles: string[] = [];
  const preTableIndices: number[] = [];
  for (let i = 0; i < tblIdx; i += 1) {
    const ch = body.children[i];
    if (ch.kind === "element" && localTag(ch.tag) === "p") {
      preTableIndices.push(i);
      const tx = getParagraphPlainText(ch).trim();
      if (tx && !isBoilerplateHeaderParagraph(tx)) {
        candidateTitles.push(tx);
      }
    }
  }

  let rawTitle = candidateTitles[0] ?? "";
  if (!rawTitle && tbl) {
    const tr0 = childElements(tbl, "tr")[0];
    const tc0 = tr0 ? childElements(tr0, "tc")[0] : undefined;
    const c0 = tc0 ? getCellPlainText(tc0).trim() : "";
    if (c0 && c0.length <= 120 && !/[。！？.!?]$/.test(c0)) {
      rawTitle = c0;
    }
  }

  let baseTitle = "";
  let partNum: number | null = null;
  if (rawTitle) {
    const parsed = parseTitleAndPart(rawTitle, fallbackFilename);
    baseTitle = parsed.baseTitle;
    partNum = parsed.partNum;
  }
  if (!baseTitle) {
    const sp = splitStemSectionAndPart(fallbackFilename);
    baseTitle = cleanPartTitleNoise(sp.section, true) || getFileStem(fallbackFilename);
    if (partNum === null) partNum = sp.partNum;
  }
  if (forceStripPart) {
    partNum = null;
  }

  // Remove all pre-table paragraphs and insert a single clean top title paragraph right at index 0
  for (let k = preTableIndices.length - 1; k >= 0; k -= 1) {
    body.children.splice(preTableIndices[k], 1);
  }
  const titleP = el("w:p");
  const displayTitle =
    partNum !== null ? `${baseTitle}-${String(partNum).padStart(2, "0")}` : baseTitle;
  setCleanTopTitleParagraph(titleP, displayTitle);
  body.children.unshift(titleP);

  return { baseTitle, partNum, titleP };
}

// ---------------- 4. Whitespace, Empty Paragraphs & Smart Curly Quotes ----------------

function cleanParagraphEdgeAndInternalWhitespace(p: XmlElement, maxSpaces = 1): void {
  // Remove leading/trailing <w:br/>, <w:cr/>, <w:tab/> inside runs
  const runs = childElements(p, "r");
  for (const r of runs) {
    while (r.children.length > 0) {
      const firstNonPrIdx = r.children.findIndex(
        (c) => !(c.kind === "element" && localTag(c.tag) === "rPr"),
      );
      if (firstNonPrIdx < 0) break;
      const node = r.children[firstNonPrIdx];
      if (node.kind === "element" && ["br", "cr", "tab"].includes(localTag(node.tag))) {
        // Only strip if there's no non-whitespace text before this run in paragraph
        const beforeHasText = runs
          .slice(0, runs.indexOf(r))
          .some((pr) => getParagraphPlainText(pr).trim().length > 0);
        if (!beforeHasText) {
          r.children.splice(firstNonPrIdx, 1);
          continue;
        }
      }
      break;
    }
  }

  const tNodes = findAllDescendants(p, "t");
  if (tNodes.length === 0) return;

  // Strip leading whitespace across leading tNodes
  for (const tNode of tNodes) {
    const cur = getElementDirectText(tNode);
    const trimmed = cur.replace(/^[\s\u3000]+/, "");
    if (trimmed !== cur) {
      setElementDirectText(tNode, trimmed);
    }
    if (trimmed.length > 0) break;
  }

  // Strip trailing whitespace across trailing tNodes
  for (let i = tNodes.length - 1; i >= 0; i -= 1) {
    const tNode = tNodes[i];
    const cur = getElementDirectText(tNode);
    const trimmed = cur.replace(/[\s\u3000]+$/, "");
    if (trimmed !== cur) {
      setElementDirectText(tNode, trimmed);
    }
    if (trimmed.length > 0) break;
  }

  // Collapse internal consecutive ASCII spaces across run boundaries
  let trailingSpaceRun = 0;
  for (const tNode of tNodes) {
    const cur = getElementDirectText(tNode);
    if (!cur) continue;
    let out = "";
    for (const ch of cur) {
      if (ch === " ") {
        trailingSpaceRun += 1;
        if (trailingSpaceRun <= maxSpaces) {
          out += ch;
        }
      } else {
        trailingSpaceRun = 0;
        out += ch;
      }
    }
    if (out !== cur) {
      setElementDirectText(tNode, out);
    }
    if (/^\s|\s$|\s{2,}/.test(out)) {
      setAttr(tNode, "xml:space", "preserve");
    } else {
      removeAttr(tNode, "xml:space");
    }
  }
}

export function cleanTableTrailingSpacesAndEmptyParagraphs(
  tbl: XmlElement | undefined,
  preserveDoubleSpaces = false,
): void {
  if (!tbl) return;
  for (const tr of childElements(tbl, "tr")) {
    const tcs = childElements(tr, "tc");
    const wholeRowEmpty = isAllEmptyRow(tr);

    tcs.forEach((tc, colIdx) => {
      const maxSp = colIdx === 2 && preserveDoubleSpaces ? 2 : 1;
      const paras = childElements(tc, "p");

      if (wholeRowEmpty) {
        // Keep exactly 1 clean empty paragraph per cell on intentional blank separator rows
        const firstP = paras[0] ?? el("w:p");
        for (const extraP of paras.slice(1)) {
          relocateMarkersBetweenParagraphs(extraP, firstP, false);
        }
        cleanParagraphEdgeAndInternalWhitespace(firstP, maxSp);
        tc.children = tc.children.filter((c) => !(c.kind === "element" && localTag(c.tag) === "p"));
        tc.children.push(firstP);
        return;
      }

      for (const p of paras) {
        cleanParagraphEdgeAndInternalWhitespace(p, maxSp);
      }

      // Remove empty paragraphs inside non-empty cells (relocating markers so comments/bookmarks aren't orphaned)
      const nonEmptyParas = paras.filter(
        (p) =>
          getParagraphPlainText(p).trim().length > 0 ||
          findAllDescendants(p, "drawing").length > 0,
      );

      if (nonEmptyParas.length === 0) {
        const keepP = paras[0] ?? el("w:p");
        for (const extraP of paras.slice(1)) {
          relocateMarkersBetweenParagraphs(extraP, keepP, false);
        }
        tc.children = tc.children.filter((c) => !(c.kind === "element" && localTag(c.tag) === "p"));
        tc.children.push(keepP);
      } else {
        for (let i = 0; i < paras.length; i += 1) {
          const p = paras[i];
          if (!nonEmptyParas.includes(p)) {
            const target =
              paras.slice(i + 1).find((np) => nonEmptyParas.includes(np)) ??
              nonEmptyParas[nonEmptyParas.length - 1];
            relocateMarkersBetweenParagraphs(p, target, target !== nonEmptyParas[nonEmptyParas.length - 1]);
          }
        }
        const keepSet = new Set(nonEmptyParas);
        tc.children = tc.children.filter(
          (c) => !(c.kind === "element" && localTag(c.tag) === "p" && !keepSet.has(c)),
        );
      }
    });
  }
}

export function convertStraightQuotesParagraph(p: XmlElement): void {
  const tNodes = findAllDescendants(p, "t");
  if (tNodes.length === 0) return;

  const texts = tNodes.map((t) => getElementDirectText(t));
  const full = texts.join("");
  if (!full.includes('"') && !full.includes("'")) return;

  let doubleOpen: boolean = true;
  let singleOpen: boolean = true;
  const chars = [...full];

  for (let i = 0; i < chars.length; i += 1) {
    const ch = chars[i];
    const prev = i > 0 ? chars[i - 1] : "";
    const next = i + 1 < chars.length ? chars[i + 1] : "";

    if (ch === '"') {
      const isOpening: boolean =
        i === 0 ||
        /[\s([{\u3000—–-]/.test(prev) ||
        (doubleOpen && !/[A-Za-z0-9.,!?;:)\]}]/.test(prev));
      chars[i] = isOpening ? "“" : "”";
      doubleOpen = !isOpening;
    } else if (ch === "'") {
      // Apostrophe / contraction inside word (don't, God's, l'esprit, d'un, qu'il) or decade ('90s) or plural possessive (disciples' faith)
      const prevIsWord = /[\p{L}\p{N}]/u.test(prev);
      const nextIsWord = /[\p{L}\p{N}]/u.test(next);
      if (prevIsWord && nextIsWord) {
        chars[i] = "’";
      } else if (
        (prev === "s" || prev === "S") &&
        singleOpen &&
        (!next || /[\s.,!?;:)\]}”]/u.test(next))
      ) {
        chars[i] = "’";
      } else {
        const isOpening: boolean =
          i === 0 ||
          /[\s([{“\u3000—–-]/.test(prev) ||
          (singleOpen && !prevIsWord);
        chars[i] = isOpening ? "‘" : "’";
        singleOpen = !isOpening;
      }
    }
  }

  let cursor = 0;
  for (let idx = 0; idx < tNodes.length; idx += 1) {
    const cpLen = [...texts[idx]].length;
    const replaced = chars.slice(cursor, cursor + cpLen).join("");
    cursor += cpLen;
    if (replaced !== texts[idx]) {
      setElementDirectText(tNodes[idx], replaced);
    }
  }
}

export function applyCurlyQuotesToTable(
  tbl: XmlElement | undefined,
  applyCol2: boolean,
  applyCol3: boolean,
): void {
  if (!tbl || (!applyCol2 && !applyCol3)) return;
  for (const tr of childElements(tbl, "tr")) {
    const tcs = childElements(tr, "tc");
    if (applyCol2 && tcs[1]) {
      for (const p of childElements(tcs[1], "p")) {
        convertStraightQuotesParagraph(p);
      }
    }
    if (applyCol3 && tcs[2]) {
      for (const p of childElements(tcs[2], "p")) {
        convertStraightQuotesParagraph(p);
      }
    }
  }
}

// ---------------- 5. Decoupled Col 2 → Col 3 Blue (#0000FF), Red (#FF0000) & Bold (<w:b/>) Sync ----------------

function getRunColorHex(rPr: XmlElement | undefined): string {
  if (!rPr) return "";
  const c = findFirstChild(rPr, "color");
  const val = (c ? getAttr(c, "w:val") : "")?.trim().toUpperCase() ?? "";
  return val === "AUTO" ? "" : val;
}

function isBlueHex(hex: string): boolean {
  if (!hex || hex.length !== 6) return false;
  if (["0000FF", "0070C0", "00B0F0", "2F5597", "4472C4", "1F4E79", "2E75B6", "0563C1"].includes(hex)) {
    return true;
  }
  const r = Number.parseInt(hex.slice(0, 2), 16);
  const g = Number.parseInt(hex.slice(2, 4), 16);
  const b = Number.parseInt(hex.slice(4, 6), 16);
  return Number.isFinite(b) && b >= 145 && b > r + 45 && b >= g + 25;
}

function isRedHex(hex: string): boolean {
  if (!hex || hex.length !== 6) return false;
  if (["FF0000", "C00000", "E00000", "D00000", "CC0000", "FF3333"].includes(hex)) {
    return true;
  }
  const r = Number.parseInt(hex.slice(0, 2), 16);
  const g = Number.parseInt(hex.slice(2, 4), 16);
  const b = Number.parseInt(hex.slice(4, 6), 16);
  return Number.isFinite(r) && r >= 150 && r > g + 55 && r > b + 55;
}

function isRunBold(rPr: XmlElement | undefined): boolean {
  if (!rPr) return false;
  const b = findFirstChild(rPr, "b");
  if (!b) return false;
  const val = (getAttr(b, "w:val") ?? "true").toLowerCase();
  return val !== "0" && val !== "false" && val !== "none";
}

function extractParagraphCharStyles(
  p: XmlElement,
  syncRed: boolean,
): { text: string; spans: StyleSpan[] } {
  let text = "";
  const charFlags: Array<{ blue: boolean; red: boolean; bold: boolean }> = [];

  // ECMA-376 §17.3.1.29: <w:pPr><w:rPr> formats ONLY the paragraph mark glyph (¶)
  // and NEVER inherits into <w:r> runs.
  const defaultBlue = false;
  const defaultRed = false;
  const defaultBold = false;

  for (const ch of p.children) {
    if (ch.kind !== "element") continue;
    const runs =
      localTag(ch.tag) === "r"
        ? [ch]
        : localTag(ch.tag) === "hyperlink"
          ? childElements(ch, "r")
          : [];
    for (const r of runs) {
      const rPr = findFirstChild(r, "rPr");
      const hex = getRunColorHex(rPr);
      const blue = hex ? isBlueHex(hex) : defaultBlue;
      const red = syncRed && (hex ? isRedHex(hex) : defaultRed);
      const bold = rPr && findFirstChild(rPr, "b") ? isRunBold(rPr) : defaultBold;
      const rText = findAllDescendants(r, "t")
        .map((t) => getElementDirectText(t))
        .join("");
      if (!rText) continue;
      text += rText;
      for (let i = 0; i < rText.length; i += 1) {
        charFlags.push({ blue, red, bold });
      }
    }
  }

  const spans: StyleSpan[] = [];
  let i = 0;
  while (i < charFlags.length) {
    const f = charFlags[i];
    if (!f.blue && !f.red && !f.bold) {
      i += 1;
      continue;
    }
    let j = i + 1;
    while (
      j < charFlags.length &&
      charFlags[j].blue === f.blue &&
      charFlags[j].red === f.red &&
      charFlags[j].bold === f.bold
    ) {
      j += 1;
    }
    if (text.slice(i, j).trim().length > 0) {
      spans.push({ start: i, end: j, blue: f.blue, red: f.red, bold: f.bold });
    }
    i = j;
  }
  return { text, spans };
}

export function splitParagraphRunsAtOffsets(p: XmlElement, offsets: number[]): void {
  const cutSet = new Set(offsets.filter((o) => o > 0));
  if (cutSet.size === 0) return;

  // Flatten runs (including unwrapping simple text runs or splitting in-place)
  let pos = 0;
  const splitContainer = (container: XmlElement) => {
    const nextChildren: XmlNode[] = [];
    for (const ch of container.children) {
      if (ch.kind !== "element") {
        nextChildren.push(ch);
        continue;
      }
      const lt = localTag(ch.tag);
      if (lt === "hyperlink") {
        splitContainer(ch);
        nextChildren.push(ch);
        continue;
      }
      if (lt !== "r") {
        nextChildren.push(ch);
        continue;
      }

      // Drop stale Word cached layout page-break markers so they never block run splitting
      ch.children = ch.children.filter(
        (sub) => !(sub.kind === "element" && localTag(sub.tag) === "lastRenderedPageBreak"),
      );

      const rPr = findFirstChild(ch, "rPr");
      const nonPrChildren = ch.children.filter(
        (sub) => !(sub.kind === "element" && localTag(sub.tag) === "rPr"),
      );
      const hasT = nonPrChildren.some(
        (sub) => sub.kind === "element" && localTag(sub.tag) === "t",
      );
      const hasOther = nonPrChildren.some(
        (sub) => !(sub.kind === "element" && localTag(sub.tag) === "t"),
      );

      // Normalize mixed runs (e.g. <w:br/> + <w:t>) into atomic sub-runs so <w:t> always splits cleanly
      const atomicRuns: XmlElement[] = [];
      if (hasT && hasOther) {
        let tBatch: XmlElement[] = [];
        const flushTBatch = () => {
          if (tBatch.length > 0) {
            const kids: XmlNode[] = [];
            if (rPr) kids.push(cloneXmlElement(rPr));
            kids.push(...tBatch);
            atomicRuns.push(el("w:r", [...ch.attrs], kids));
            tBatch = [];
          }
        };
        for (const sub of nonPrChildren) {
          if (sub.kind === "element" && localTag(sub.tag) === "t") {
            tBatch.push(sub);
          } else {
            flushTBatch();
            const kids: XmlNode[] = [];
            if (rPr) kids.push(cloneXmlElement(rPr));
            kids.push(sub);
            atomicRuns.push(el("w:r", [...ch.attrs], kids));
          }
        }
        flushTBatch();
      } else {
        atomicRuns.push(ch);
      }

      for (const ar of atomicRuns) {
        const tNodes = childElements(ar, "t");
        const otherNonPr = ar.children.filter(
          (sub) =>
            !(sub.kind === "element" && (localTag(sub.tag) === "rPr" || localTag(sub.tag) === "t")),
        );
        if (tNodes.length === 0 || otherNonPr.length > 0) {
          const rLen = findAllDescendants(ar, "t").reduce(
            (acc, t) => acc + getElementDirectText(t).length,
            0,
          );
          pos += rLen;
          nextChildren.push(ar);
          continue;
        }

        const rText = tNodes.map((t) => getElementDirectText(t)).join("");
        const rStart = pos;
        const rEnd = pos + rText.length;
        pos = rEnd;

        const internalCuts = [...cutSet]
          .filter((c) => c > rStart && c < rEnd)
          .sort((a, b) => a - b);
        if (internalCuts.length === 0) {
          nextChildren.push(ar);
          continue;
        }

        const arRpr = findFirstChild(ar, "rPr");
        const pts = [rStart, ...internalCuts, rEnd];
        for (let k = 0; k + 1 < pts.length; k += 1) {
          const slice = rText.slice(pts[k] - rStart, pts[k + 1] - rStart);
          if (!slice) continue;
          const tEl = el("w:t", [], [txt(slice)]);
          if (/^\s|\s$|\s{2,}/.test(slice)) {
            setAttr(tEl, "xml:space", "preserve");
          }
          const newRunChildren: XmlNode[] = [];
          if (arRpr) newRunChildren.push(cloneXmlElement(arRpr));
          newRunChildren.push(tEl);
          nextChildren.push(el("w:r", [...ar.attrs], newRunChildren));
        }
      }
    }
    container.children = nextChildren;
  };

  splitContainer(p);
}

function setRunBlueRedBold(
  r: XmlElement,
  opts: { blue: boolean; red: boolean; bold: boolean },
  syncRed: boolean,
): void {
  let rPr = findFirstChild(r, "rPr");
  if (!rPr) {
    rPr = el("w:rPr");
    r.children.unshift(rPr);
  }

  // Bold
  rPr.children = rPr.children.filter(
    (c) => !(c.kind === "element" && (localTag(c.tag) === "b" || localTag(c.tag) === "bCs")),
  );
  if (opts.bold) {
    upsertOrderedChild(rPr, "w:b", RPR_TAG_ORDER);
    upsertOrderedChild(rPr, "w:bCs", RPR_TAG_ORDER);
  }

  // Color
  const existingHex = getRunColorHex(rPr);
  if (opts.red && syncRed) {
    const cEl = upsertOrderedChild(rPr, "w:color", RPR_TAG_ORDER);
    cEl.attrs = [["w:val", "FF0000"]];
  } else if (opts.blue) {
    const cEl = upsertOrderedChild(rPr, "w:color", RPR_TAG_ORDER);
    cEl.attrs = [["w:val", "0000FF"]];
  } else {
    // Strip blue (and red if syncRed is enabled), leaving black/default clean
    if (isBlueHex(existingHex) || (syncRed && isRedHex(existingHex))) {
      rPr.children = rPr.children.filter(
        (c) => !(c.kind === "element" && localTag(c.tag) === "color"),
      );
    }
  }
  sortElementChildrenByOrder(rPr, RPR_TAG_ORDER);
}

function coalesceAdjacentIdenticalRuns(p: XmlElement): void {
  const next: XmlNode[] = [];
  for (const ch of p.children) {
    if (
      ch.kind === "element" &&
      localTag(ch.tag) === "r" &&
      next.length > 0 &&
      next[next.length - 1].kind === "element" &&
      localTag((next[next.length - 1] as XmlElement).tag) === "r"
    ) {
      const prevR = next[next.length - 1] as XmlElement;
      const prevT = childElements(prevR, "t");
      const curT = childElements(ch, "t");
      const prevOnlyPrAndT = prevR.children.every(
        (x) => x.kind === "element" && ["rPr", "t"].includes(localTag(x.tag)),
      );
      const curOnlyPrAndT = ch.children.every(
        (x) => x.kind === "element" && ["rPr", "t"].includes(localTag(x.tag)),
      );
      if (prevT.length === 1 && curT.length === 1 && prevOnlyPrAndT && curOnlyPrAndT) {
        const prevPr = findFirstChild(prevR, "rPr");
        const curPr = findFirstChild(ch, "rPr");
        const prevSig = prevPr ? new TextDecoder().decode(serializeOoxmlBytes(prevPr, false)) : "";
        const curSig = curPr ? new TextDecoder().decode(serializeOoxmlBytes(curPr, false)) : "";
        if (prevSig === curSig) {
          const mergedText = getElementDirectText(prevT[0]) + getElementDirectText(curT[0]);
          setElementDirectText(prevT[0], mergedText);
          if (/^\s|\s$|\s{2,}/.test(mergedText)) {
            setAttr(prevT[0], "xml:space", "preserve");
          } else {
            removeAttr(prevT[0], "xml:space");
          }
          continue;
        }
      }
    }
    next.push(ch);
  }
  p.children = next;
}

export function applyStyleSpansToParagraph(
  p: XmlElement,
  spans: StyleSpan[],
  syncRed: boolean,
): void {
  // Strip b, bCs, and blue/red color from pPr/rPr so pilcrow formatting stays clean
  const pPr = findFirstChild(p, "pPr");
  const pRpr = pPr ? findFirstChild(pPr, "rPr") : undefined;
  if (pRpr) {
    const pHex = getRunColorHex(pRpr);
    pRpr.children = pRpr.children.filter(
      (c) =>
        !(
          c.kind === "element" &&
          (localTag(c.tag) === "b" ||
            localTag(c.tag) === "bCs" ||
            (localTag(c.tag) === "color" && (isBlueHex(pHex) || isRedHex(pHex))))
        ),
    );
  }

  const cuts: number[] = [];
  for (const sp of spans) {
    cuts.push(sp.start, sp.end);
  }
  splitParagraphRunsAtOffsets(p, cuts);

  let pos = 0;
  const applyToRunsIn = (container: XmlElement) => {
    for (const ch of container.children) {
      if (ch.kind !== "element") continue;
      if (localTag(ch.tag) === "hyperlink") {
        applyToRunsIn(ch);
        continue;
      }
      if (localTag(ch.tag) !== "r") continue;
      const rText = findAllDescendants(ch, "t")
        .map((t) => getElementDirectText(t))
        .join("");
      const rStart = pos;
      const rEnd = pos + rText.length;
      pos = rEnd;
      if (!rText) continue;

      const mid = (rStart + rEnd) / 2;
      let blue = false;
      let red = false;
      let bold = false;
      for (const sp of spans) {
        if (sp.start <= mid && mid < sp.end) {
          if (sp.blue) blue = true;
          if (sp.red) red = true;
          if (sp.bold) bold = true;
        }
      }
      setRunBlueRedBold(ch, { blue, red, bold }, syncRed);
    }
  };

  applyToRunsIn(p);
  coalesceAdjacentIdenticalRuns(p);
}

interface QuotePairSpan {
  outerStart: number;
  innerStart: number;
  innerEnd: number;
  outerEnd: number;
}

const QUOTE_OPEN_TO_CLOSERS: Array<[string, string[]]> = [
  ["“", ["”"]],
  ["«", ["»"]],
  ["»", ["«"]],
  ["„", ["”", "“"]],
  ["「", ["」"]],
  ["『", ["』"]],
  ["”", ["”"]],
  ['"', ['"']],
];

function findTopLevelQuotes(text: string): QuotePairSpan[] {
  const results: QuotePairSpan[] = [];
  let i = 0;
  const n = text.length;

  while (i < n) {
    let matchedSpec: [string, string[]] | null = null;
    for (const spec of QUOTE_OPEN_TO_CLOSERS) {
      if (text[i] === spec[0]) {
        matchedSpec = spec;
        break;
      }
    }
    if (!matchedSpec) {
      i += 1;
      continue;
    }

    const [openCh, closers] = matchedSpec;
    const outerStart = i;
    const innerStart = i + openCh.length;
    let j = innerStart;
    let depth = 1;
    let foundEnd = -1;
    let matchedCloseLen = 1;
    const symmetric = closers.length === 1 && closers[0] === openCh;

    while (j < n) {
      const ch = text[j];
      if (!symmetric) {
        if (ch === openCh) {
          depth += 1;
        } else if (closers.includes(ch)) {
          depth -= 1;
          if (depth === 0) {
            foundEnd = j;
            matchedCloseLen = ch.length;
            break;
          }
        }
      } else if (closers.includes(ch)) {
        foundEnd = j;
        matchedCloseLen = ch.length;
        break;
      }
      j += 1;
    }

    if (foundEnd >= innerStart) {
      results.push({
        outerStart,
        innerStart,
        innerEnd: foundEnd,
        outerEnd: foundEnd + matchedCloseLen,
      });
      i = foundEnd + matchedCloseLen;
    } else {
      i += 1;
    }
  }
  return results;
}

// Enforce quote boundary rule: outer quote marks & post-quote citations must NEVER be bolded
function enforceQuoteBoundaryConsistency(text: string, spans: StyleSpan[]): StyleSpan[] {
  if (spans.length === 0) return spans;
  const quotes = findTopLevelQuotes(text);
  const citSpans = findPostQuoteCitationSpans(text);

  const flags = Array.from({ length: text.length }, () => ({
    blue: false,
    red: false,
    bold: false,
  }));
  for (const sp of spans) {
    const s = Math.max(0, sp.start);
    const e = Math.min(text.length, sp.end);
    for (let i = s; i < e; i += 1) {
      if (sp.blue) flags[i].blue = true;
      if (sp.red) flags[i].red = true;
      if (sp.bold) flags[i].bold = true;
    }
  }

  for (const q of quotes) {
    // Check if inner quote is predominantly bold (>= 75% of non-space chars)
    let nonSpace = 0;
    let boldCnt = 0;
    for (let i = q.innerStart; i < q.innerEnd; i += 1) {
      if (!/\s/.test(text[i])) {
        nonSpace += 1;
        if (flags[i].bold) boldCnt += 1;
      }
    }
    // Outer opening and closing quote marks are NEVER bold when paragraph isn't 100% bold heading
    const hasOutsideText =
      text.slice(0, q.outerStart).trim().length > 0 ||
      text.slice(q.outerEnd).trim().length > 0;
    if (hasOutsideText) {
      for (let i = q.outerStart; i < q.innerStart; i += 1) flags[i].bold = false;
      for (let i = q.innerEnd; i < q.outerEnd; i += 1) flags[i].bold = false;
      if (nonSpace >= 6 && boldCnt / nonSpace >= 0.85) {
        for (let i = q.innerStart; i < q.innerEnd; i += 1) {
          flags[i].bold = true;
        }
      }
    }
  }

  for (const [cs, ce] of citSpans) {
    for (let i = Math.max(0, cs); i < Math.min(text.length, ce); i += 1) {
      flags[i].bold = false;
    }
  }

  const out: StyleSpan[] = [];
  let idx = 0;
  while (idx < flags.length) {
    const f = flags[idx];
    if (!f.blue && !f.red && !f.bold) {
      idx += 1;
      continue;
    }
    let j = idx + 1;
    while (
      j < flags.length &&
      flags[j].blue === f.blue &&
      flags[j].red === f.red &&
      flags[j].bold === f.bold
    ) {
      j += 1;
    }
    if (text.slice(idx, j).trim().length > 0) {
      out.push({ start: idx, end: j, blue: f.blue, red: f.red, bold: f.bold });
    }
    idx = j;
  }
  return out;
}

const LEADING_PREFIX_RE =
  /^(\s*(?:(?:Question|Answer|Q|A|Pregunta|Respuesta|Pergunta|Resposta|Frage|Antwort|Domanda|Risposta|Вопрос|Ответ|질문|답변|คำถาม|คำตอบ|Câu hỏi|Trả lời|Pertanyaan|Jawaban)\s*\d*\s*[:：.]|(?:[IVXLCDM]+\.|[0-9]{1,3}[.、)）]|\([0-9]{1,3}\)|（[0-9]{1,3}）)\s*|\[[^[\]\n]{1,65}\]\s*|【[^】\n]{1,65}】\s*|[\p{L}\p{M}][\p{L}\p{M}\s.'’-]{0,45}(?:[:：]|-(?=\s))))/iu;

interface ParenPairSpan {
  outerStart: number;
  innerStart: number;
  innerEnd: number;
  outerEnd: number;
}

function findTopLevelParens(text: string): ParenPairSpan[] {
  const results: ParenPairSpan[] = [];
  const n = text.length;
  let i = 0;
  while (i < n) {
    const ch = text[i];
    if (ch !== "(" && ch !== "（") {
      i += 1;
      continue;
    }
    const outerStart = i;
    const innerStart = i + 1;
    let depth = 1;
    let foundEnd = -1;
    for (let j = innerStart; j < n; j += 1) {
      const cj = text[j];
      if (cj === "\n") break;
      if (cj === "(" || cj === "（") {
        depth += 1;
      } else if (cj === ")" || cj === "）") {
        depth -= 1;
        if (depth === 0) {
          foundEnd = j;
          break;
        }
      }
    }
    if (foundEnd >= innerStart) {
      results.push({
        outerStart,
        innerStart,
        innerEnd: foundEnd,
        outerEnd: foundEnd + 1,
      });
      i = foundEnd + 1;
    } else {
      i += 1;
    }
  }
  return results;
}

const NUMBERED_STANZA_RE = /^\s*\d{1,3}(?:[.、)\s])\s*\S/;

function splitProportionalUnits(text: string): Array<{ start: number; end: number }> {
  const units: Array<{ start: number; end: number }> = [];
  // Split on whitespace or individual CJK/Thai/Myanmar/Khmer/Lao characters for smooth proportional mapping
  const re = /[A-Za-z0-9\u00C0-\u024F\u0370-\u052F]+|[^\s]/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    units.push({ start: m.index, end: m.index + m[0].length });
  }
  return units;
}

export function localAlignCol3Spans(
  enText: string,
  enSpans: StyleSpan[],
  targetText: string,
): StyleSpan[] {
  if (!enText.trim() || !targetText.trim() || enSpans.length === 0) return [];
  const enUnits = splitProportionalUnits(enText);
  const tgUnits = splitProportionalUnits(targetText);
  if (enUnits.length === 0 || tgUnits.length === 0) return [];

  const mapped: StyleSpan[] = [];
  for (const sp of enSpans) {
    // Check if span matches a quote in English and target has matching quote count/index
    let firstU = enUnits.findIndex((u) => u.end > sp.start);
    if (firstU < 0) firstU = 0;
    let lastU = -1;
    for (let k = enUnits.length - 1; k >= 0; k -= 1) {
      if (enUnits[k].start < sp.end) {
        lastU = k;
        break;
      }
    }
    if (lastU < firstU) continue;

    const startRatio = firstU / enUnits.length;
    const endRatio = (lastU + 1) / enUnits.length;

    const tgFirst = Math.min(
      tgUnits.length - 1,
      Math.max(0, Math.floor(startRatio * tgUnits.length)),
    );
    const tgLast = Math.min(
      tgUnits.length - 1,
      Math.max(tgFirst, Math.ceil(endRatio * tgUnits.length) - 1),
    );

    const charStart = sp.start === 0 ? 0 : tgUnits[tgFirst].start;
    const charEnd =
      sp.end >= enText.trimEnd().length ? targetText.length : tgUnits[tgLast].end;

    if (charEnd > charStart) {
      mapped.push({
        start: charStart,
        end: charEnd,
        blue: sp.blue,
        red: sp.red,
        bold: sp.bold,
      });
    }
  }
  return enforceQuoteBoundaryConsistency(targetText, mapped);
}

function buildTaggedEnglishForAi(enText: string, spans: StyleSpan[]): string {
  if (spans.length === 0) return enText;
  const sorted = [...spans].sort((a, b) => a.start - b.start);
  let out = "";
  let cursor = 0;
  for (const sp of sorted) {
    if (sp.start < cursor) continue;
    out += enText.slice(cursor, sp.start);
    const tag = sp.red && sp.bold
      ? "RB"
      : sp.red
        ? "RD"
        : sp.blue && sp.bold
          ? "BB"
          : sp.blue
            ? "BL"
            : "BD";
    out += `<${tag}>${enText.slice(sp.start, sp.end)}</${tag}>`;
    cursor = sp.end;
  }
  out += enText.slice(cursor);
  return out;
}

function parseAiTaggedTargetSpans(
  tagged: string,
  expectedPlain: string,
  syncRed: boolean,
): StyleSpan[] | null {
  const tagRe = /<(\/?)(BB|BL|BD|RB|RD)>/g;
  let stripped = "";
  const active = { BB: 0, BL: 0, BD: 0, RB: 0, RD: 0 };
  const charFlags: Array<{ blue: boolean; red: boolean; bold: boolean }> = [];

  let lastIdx = 0;
  let m: RegExpExecArray | null;
  const pushChunk = (chunk: string) => {
    for (let i = 0; i < chunk.length; i += 1) {
      stripped += chunk[i];
      charFlags.push({
        blue: active.BB > 0 || active.BL > 0,
        red: syncRed && (active.RB > 0 || active.RD > 0),
        bold: active.BB > 0 || active.BD > 0 || active.RB > 0,
      });
    }
  };

  while ((m = tagRe.exec(tagged)) !== null) {
    if (m.index > lastIdx) {
      pushChunk(tagged.slice(lastIdx, m.index));
    }
    const isClose = m[1] === "/";
    const tName = m[2] as keyof typeof active;
    active[tName] = Math.max(0, active[tName] + (isClose ? -1 : 1));
    lastIdx = m.index + m[0].length;
  }
  if (lastIdx < tagged.length) {
    pushChunk(tagged.slice(lastIdx));
  }

  // Strict zero-text-mutation verification (ignoring only whitespace differences if minor, else exact match)
  const normA = stripped.replace(/\s+/g, " ").trim();
  const normB = expectedPlain.replace(/\s+/g, " ").trim();
  if (stripped !== expectedPlain) {
    if (normA !== normB) return null;
    // Remap non-whitespace char flags onto exact expectedPlain
    const nonWsFlags = charFlags.filter((_, idx) => !/\s/.test(stripped[idx]));
    let ptr = 0;
    const remapped: Array<{ blue: boolean; red: boolean; bold: boolean }> = [];
    for (let i = 0; i < expectedPlain.length; i += 1) {
      if (/\s/.test(expectedPlain[i])) {
        const prev = remapped.length > 0 ? remapped[remapped.length - 1] : { blue: false, red: false, bold: false };
        remapped.push({ ...prev });
      } else {
        remapped.push(nonWsFlags[ptr] ?? { blue: false, red: false, bold: false });
        ptr += 1;
      }
    }
    if (ptr !== nonWsFlags.length) return null;
    charFlags.splice(0, charFlags.length, ...remapped);
  }

  const out: StyleSpan[] = [];
  let i = 0;
  while (i < charFlags.length) {
    const f = charFlags[i];
    if (!f.blue && !f.red && !f.bold) {
      i += 1;
      continue;
    }
    let j = i + 1;
    while (
      j < charFlags.length &&
      charFlags[j].blue === f.blue &&
      charFlags[j].red === f.red &&
      charFlags[j].bold === f.bold
    ) {
      j += 1;
    }
    if (expectedPlain.slice(i, j).trim().length > 0) {
      out.push({ start: i, end: j, blue: f.blue, red: f.red, bold: f.bold });
    }
    i = j;
  }
  return enforceQuoteBoundaryConsistency(expectedPlain, out);
}

function tryDeterministicParagraphSync(
  enText: string,
  enSpans: StyleSpan[],
  tgText: string,
): StyleSpan[] | null {
  const enTrim = enText.trim();
  const tgTrim = tgText.trim();
  if (!enTrim || !tgTrim) return [];
  if (enSpans.length === 0) return [];

  // Case A: Whole English paragraph uniformly styled (100% of non-whitespace chars share exact same style)
  let nonWs = 0;
  const first = enSpans[0];
  let sameAsFirst = 0;
  for (let i = 0; i < enText.length; i += 1) {
    if (/\s/.test(enText[i])) continue;
    nonWs += 1;
    const hit = enSpans.find((sp) => sp.start <= i && i < sp.end);
    if (
      hit &&
      hit.blue === first.blue &&
      hit.red === first.red &&
      hit.bold === first.bold
    ) {
      sameAsFirst += 1;
    }
  }
  if (nonWs > 0 && sameAsFirst === nonWs) {
    const fullSpan: StyleSpan[] = [
      { start: 0, end: tgText.length, blue: first.blue, red: first.red, bold: first.bold },
    ];
    // If paragraph has quotes + trailing citation, unbold outer quote marks & citation
    return enforceQuoteBoundaryConsistency(tgText, fullSpan);
  }

  // Case B: Numbered Scripture/Hymn Stanza ("3 As far as..." -> unstyled leading number + styled body)
  if (
    enSpans.length === 1 &&
    NUMBERED_STANZA_RE.test(enText) &&
    NUMBERED_STANZA_RE.test(tgText) &&
    /^\s*\d{1,3}[.、)\s]*$/.test(enText.slice(0, enSpans[0].start)) &&
    enSpans[0].end >= enText.trimEnd().length - 1
  ) {
    const tgNumM = /^(\s*\d{1,3}[.、)\s]+)/.exec(tgText);
    if (tgNumM) {
      return enforceQuoteBoundaryConsistency(tgText, [
        {
          start: tgNumM[1].length,
          end: tgText.length,
          blue: enSpans[0].blue,
          red: enSpans[0].red,
          bold: enSpans[0].bold,
        },
      ]);
    }
  }

  // Case C: Single leading speaker / Q&A / outline prefix ("Question 10: ..." -> "Pregunta 10: ...")
  if (enSpans.length === 1 && enSpans[0].start <= 2) {
    const enPref = LEADING_PREFIX_RE.exec(enText);
    const tgPref = LEADING_PREFIX_RE.exec(tgText);
    if (
      enPref &&
      tgPref &&
      Math.abs(enPref[1].trimEnd().length - enSpans[0].end) <= 2 &&
      enText.slice(enSpans[0].end).trim().length > 0 &&
      tgText.slice(tgPref[1].length).trim().length > 0
    ) {
      return [
        {
          start: 0,
          end: tgPref[1].trimEnd().length,
          blue: enSpans[0].blue,
          red: enSpans[0].red,
          bold: enSpans[0].bold,
        },
      ];
    }
  }

  // Case D: Unified Anchor-Based Deterministic Sync!
  // Handles in a single pass:
  //   a) Optional leading speaker prefix ([0000FF:B]Lili: -> 【Lilis】)
  //   b) Pre-quote speaker introducer clause ([0000FF]Almighty God says: “...)
  //   c) 1-to-1 top-level quotes + post-quote citations (including trailing citation period)
  //   d) 1-to-1 top-level parentheticals (...) / （...） (including parentheticals wrapping quotes like (“...”))
  const allEnParens = findTopLevelParens(enText);
  const allTgParens = findTopLevelParens(tgText);

  // Exclude quotes nested inside top-level parentheticals (e.g. R60 (“A man leaves...”) or French citation « ... » inside (...))
  const enQuotes = findTopLevelQuotes(enText).filter(
    (q) => !allEnParens.some((p) => p.outerStart <= q.outerStart && q.outerEnd <= p.outerEnd),
  );
  const tgQuotes = findTopLevelQuotes(tgText).filter(
    (q) => !allTgParens.some((p) => p.outerStart <= q.outerStart && q.outerEnd <= p.outerEnd),
  );

  if (enQuotes.length === tgQuotes.length) {
    const resultSpans: StyleSpan[] = [];
    const coveredEnRanges: Array<[number, number]> = [];

    // a) Check optional leading speaker prefix before first structural anchor
    const enLeadPref = LEADING_PREFIX_RE.exec(enText);
    const tgLeadPref = LEADING_PREFIX_RE.exec(tgText);
    let prefixHandledEnd = 0;
    let tgPrefixHandledEnd = 0;
    const firstEnAnchorPos = Math.min(
      enQuotes[0]?.outerStart ?? enText.length,
      allEnParens[0]?.outerStart ?? enText.length,
    );
    if (
      enLeadPref &&
      tgLeadPref &&
      enLeadPref[1].trimEnd().length <= firstEnAnchorPos
    ) {
      const leadEnd = enLeadPref[1].trimEnd().length;
      const hitPref = enSpans.find(
        (s) => s.start <= 2 && Math.abs(s.end - leadEnd) <= 2,
      );
      if (hitPref) {
        prefixHandledEnd = Math.max(leadEnd, hitPref.end);
        tgPrefixHandledEnd = tgLeadPref[1].length;
        coveredEnRanges.push([0, prefixHandledEnd]);
        resultSpans.push({
          start: 0,
          end: tgLeadPref[1].trimEnd().length,
          blue: hitPref.blue,
          red: hitPref.red,
          bold: hitPref.bold,
        });
      }
    }

    const enCitsDetected = findPostQuoteCitationSpans(enText);
    const usedEnCitParens = new Set<ParenPairSpan>();
    const usedTgCitParens = new Set<ParenPairSpan>();
    let anchorsValid = true;
    let prevEnBound = prefixHandledEnd;
    let prevTgBound = tgPrefixHandledEnd;

    // b) & c) Process 1-to-1 top-level quotes, pre-quote introducer clauses, and post-quote citations
    for (let qIdx = 0; qIdx < enQuotes.length; qIdx += 1) {
      const eq = enQuotes[qIdx];
      const tq = tgQuotes[qIdx];

      // b) Check pre-quote speaker introducer clause right before eq.outerStart
      if (eq.outerStart > prevEnBound) {
        const beforeEn = enText.slice(prevEnBound, eq.outerStart);
        if (beforeEn.trim().length > 0 && /(?:[:：,，]\s*|\s+)$/.test(beforeEn)) {
          const searchEn = beforeEn.replace(/[:：.,，。]\s*$/, "");
          let lastSentEndEn = -1;
          const sentRe = /[.!?。！？；;։]\s*/g;
          let sm: RegExpExecArray | null;
          while ((sm = sentRe.exec(searchEn)) !== null) {
            lastSentEndEn = sm.index + sm[0].length;
          }
          const enIntroStart =
            lastSentEndEn >= 0 ? prevEnBound + lastSentEndEn : prevEnBound;

          let introNonWs = 0;
          let iBlueCnt = 0;
          let iRedCnt = 0;
          let iBoldCnt = 0;
          let anyIntroStyled = false;
          for (let pos = enIntroStart; pos < eq.outerStart; pos += 1) {
            if (/\s/.test(enText[pos])) continue;
            introNonWs += 1;
            const hit = enSpans.find((s) => s.start <= pos && pos < s.end);
            if (hit && (hit.blue || hit.red || hit.bold)) {
              anyIntroStyled = true;
              if (hit.blue) iBlueCnt += 1;
              if (hit.red) iRedCnt += 1;
              if (hit.bold) iBoldCnt += 1;
            }
          }

          if (anyIntroStyled && introNonWs > 0) {
            const iBlue = iBlueCnt / introNonWs >= 0.85;
            const iRed = iRedCnt / introNonWs >= 0.85;
            const iBold = iBoldCnt / introNonWs >= 0.85;
            const uniformIntro =
              (iBlue || iRed || iBold) &&
              [...Array(eq.outerStart - enIntroStart).keys()].every((off) => {
                const p = enIntroStart + off;
                if (/\s/.test(enText[p])) return true;
                const h = enSpans.find((s) => s.start <= p && p < s.end);
                return (
                  Boolean(h?.blue) === iBlue &&
                  Boolean(h?.red) === iRed &&
                  Boolean(h?.bold) === iBold
                );
              });

            if (uniformIntro && tq.outerStart > prevTgBound) {
              const beforeTg = tgText.slice(prevTgBound, tq.outerStart);
              const searchTg = beforeTg.replace(/[:：.,，。]\s*$/, "");
              let lastSentEndTg = -1;
              const tgSentRe = /[.!?。！？；;։]\s*/g;
              let tm: RegExpExecArray | null;
              while ((tm = tgSentRe.exec(searchTg)) !== null) {
                lastSentEndTg = tm.index + tm[0].length;
              }
              const tgIntroStart =
                lastSentEndTg >= 0 ? prevTgBound + lastSentEndTg : prevTgBound;
              const enHadPrecedingUnstyled =
                enText.slice(prevEnBound, enIntroStart).trim().length > 0;
              const tgHadPrecedingText =
                tgText.slice(prevTgBound, tgIntroStart).trim().length > 0;

              if (
                tgText.slice(tgIntroStart, tq.outerStart).trim().length > 0 &&
                (!enHadPrecedingUnstyled || tgHadPrecedingText)
              ) {
                coveredEnRanges.push([enIntroStart, eq.outerStart]);
                resultSpans.push({
                  start: tgIntroStart,
                  end: tq.outerStart,
                  blue: iBlue,
                  red: iRed,
                  bold: iBold,
                });
              } else {
                anchorsValid = false;
                break;
              }
            }
          }
        }
      }

      // c) Measure dominant style inside English quote inner text
      coveredEnRanges.push([eq.outerStart, eq.outerEnd]);
      let innerTotal = 0;
      let blueCnt = 0;
      let redCnt = 0;
      let boldCnt = 0;
      for (let pos = eq.innerStart; pos < eq.innerEnd; pos += 1) {
        if (/\s/.test(enText[pos])) continue;
        innerTotal += 1;
        const hit = enSpans.find((s) => s.start <= pos && pos < s.end);
        if (hit?.blue) blueCnt += 1;
        if (hit?.red) redCnt += 1;
        if (hit?.bold) boldCnt += 1;
      }
      if (innerTotal > 0) {
        const qBlue = blueCnt / innerTotal >= 0.7;
        const qRed = redCnt / innerTotal >= 0.7;
        const qBold = boldCnt / innerTotal >= 0.7;

        // Check outer quote marks color in English (never fallback to inner quote color when outer quote is black!)
        const outerHit = enSpans.find(
          (s) => s.start <= eq.outerStart && eq.outerStart < s.end,
        );
        const outerBlue = Boolean(outerHit?.blue);
        const outerRed = Boolean(outerHit?.red);

        if (outerBlue || outerRed) {
          resultSpans.push({
            start: tq.outerStart,
            end: tq.innerStart,
            blue: outerBlue,
            red: outerRed,
            bold: false,
          });
        }
        if (qBlue || qRed || qBold) {
          resultSpans.push({
            start: tq.innerStart,
            end: tq.innerEnd,
            blue: qBlue,
            red: qRed,
            bold: qBold,
          });
        }
        if (outerBlue || outerRed) {
          resultSpans.push({
            start: tq.innerEnd,
            end: tq.outerEnd,
            blue: outerBlue,
            red: outerRed,
            bold: false,
          });
        }
      }

      prevEnBound = eq.outerEnd;
      prevTgBound = tq.outerEnd;

      // Post-quote citation right after eq.outerEnd (matched against balanced top-level parens in all languages)
      const eCitParen = allEnParens.find(
        (ep) =>
          ep.outerStart >= eq.outerEnd &&
          /^\s*$/.test(enText.slice(eq.outerEnd, ep.outerStart)) &&
          enCitsDetected.some(([cs, ce]) => cs === ep.outerStart && ce === ep.outerEnd),
      );
      const tCitParen = eCitParen
        ? allTgParens.find(
            (tp) =>
              tp.outerStart >= tq.outerEnd &&
              /^\s*$/.test(tgText.slice(tq.outerEnd, tp.outerStart)),
          )
        : undefined;

      if (eCitParen && tCitParen) {
        usedEnCitParens.add(eCitParen);
        usedTgCitParens.add(tCitParen);
        coveredEnRanges.push([eCitParen.outerStart, eCitParen.outerEnd]);
        const citMid = Math.floor((eCitParen.outerStart + eCitParen.outerEnd) / 2);
        const citHit = enSpans.find((s) => s.start <= citMid && citMid < s.end);
        if (citHit && (citHit.blue || citHit.red)) {
          resultSpans.push({
            start: tCitParen.outerStart,
            end: tCitParen.outerEnd,
            blue: citHit.blue,
            red: citHit.red,
            bold: false,
          });
        }

        // Also mirror styled sentence-ending period right after citation (e.g. `(The Word, ...).[0000FF]`)
        let enAfterCit = eCitParen.outerEnd;
        if (enAfterCit < enText.length && /[.。։]/.test(enText[enAfterCit])) {
          const dotHit = enSpans.find(
            (s) => s.start <= enAfterCit && enAfterCit < s.end,
          );
          if (dotHit && (dotHit.blue || dotHit.red)) {
            coveredEnRanges.push([enAfterCit, enAfterCit + 1]);
            if (
              tCitParen.outerEnd < tgText.length &&
              /[.。։]/.test(tgText[tCitParen.outerEnd])
            ) {
              resultSpans.push({
                start: tCitParen.outerEnd,
                end: tCitParen.outerEnd + 1,
                blue: dotHit.blue,
                red: dotHit.red,
                bold: false,
              });
            }
          }
          enAfterCit += 1;
        }
        prevEnBound = enAfterCit;
        prevTgBound =
          tCitParen.outerEnd < tgText.length &&
          /[.。։]/.test(tgText[tCitParen.outerEnd])
            ? tCitParen.outerEnd + 1
            : tCitParen.outerEnd;
      }
    }

    // d) 1-to-1 top-level parentheticals (...) / （...） excluding post-quote citations & leading outline numbers
    if (anchorsValid) {
      const enParens = allEnParens.filter(
        (p) => !usedEnCitParens.has(p) && p.outerEnd > prefixHandledEnd,
      );
      const tgParens = allTgParens.filter(
        (p) => !usedTgCitParens.has(p) && p.outerEnd > tgPrefixHandledEnd,
      );
      const anyStyledEnParen = enParens.some((ep) =>
        enSpans.some((sp) => sp.start < ep.outerEnd && sp.end > ep.outerStart),
      );

      if (anyStyledEnParen) {
        if (enParens.length !== tgParens.length) {
          anchorsValid = false;
        } else {
          for (let pIdx = 0; pIdx < enParens.length; pIdx += 1) {
            const ep = enParens[pIdx];
            const tp = tgParens[pIdx];
            let innerNonWs = 0;
            let pBlueCnt = 0;
            let pRedCnt = 0;
            let pBoldCnt = 0;
            let anyParenInnerStyled = false;
            for (let pos = ep.innerStart; pos < ep.innerEnd; pos += 1) {
              if (/\s/.test(enText[pos])) continue;
              innerNonWs += 1;
              const hit = enSpans.find((s) => s.start <= pos && pos < s.end);
              if (hit && (hit.blue || hit.red || hit.bold)) {
                anyParenInnerStyled = true;
                if (hit.blue) pBlueCnt += 1;
                if (hit.red) pRedCnt += 1;
                if (hit.bold) pBoldCnt += 1;
              }
            }
            if (!anyParenInnerStyled) {
              coveredEnRanges.push([ep.outerStart, ep.outerEnd]);
              continue;
            }
            if (innerNonWs === 0) continue;
            const pBlue = pBlueCnt / innerNonWs >= 0.7;
            const pRed = pRedCnt / innerNonWs >= 0.7;
            const pBold = pBoldCnt / innerNonWs >= 0.7;
            if (!pBlue && !pRed && !pBold) {
              anchorsValid = false;
              break;
            }

            coveredEnRanges.push([ep.outerStart, ep.outerEnd]);
            const openHit = enSpans.find(
              (s) => s.start <= ep.outerStart && ep.outerStart < s.end,
            );
            const closePos = ep.innerEnd;
            const closeHit = enSpans.find(
              (s) => s.start <= closePos && closePos < s.end,
            );
            const openBlue = Boolean(openHit?.blue);
            const openRed = Boolean(openHit?.red);
            const openBold = Boolean(openHit?.bold);
            const closeBlue = Boolean(closeHit?.blue);
            const closeRed = Boolean(closeHit?.red);
            const closeBold = Boolean(closeHit?.bold);

            if (openBlue || openRed || openBold) {
              resultSpans.push({
                start: tp.outerStart,
                end: tp.innerStart,
                blue: openBlue,
                red: openRed,
                bold: openBold,
              });
            }
            resultSpans.push({
              start: tp.innerStart,
              end: tp.innerEnd,
              blue: pBlue,
              red: pRed,
              bold: pBold,
            });
            if (closeBlue || closeRed || closeBold) {
              resultSpans.push({
                start: tp.innerEnd,
                end: tp.outerEnd,
                blue: closeBlue,
                red: closeRed,
                bold: closeBold,
              });
            }
          }
        }
      }
    }

    if (anchorsValid && coveredEnRanges.length > 0) {
      const allExplained = enSpans.every((sp) => {
        for (let pos = sp.start; pos < sp.end; pos += 1) {
          if (/\s/.test(enText[pos])) continue;
          const isCov = coveredEnRanges.some(([cs, ce]) => cs <= pos && pos < ce);
          if (!isCov) return false;
        }
        return true;
      });
      if (allExplained) {
        return enforceQuoteBoundaryConsistency(tgText, resultSpans);
      }
    }
  }

  return null;
}

export async function syncTableCol3BlueRedBold(opts: {
  tbl: XmlElement | undefined;
  langCode: string;
  enableAiCol3: boolean;
  syncRed: boolean;
  aiAlignSpans?: PartAiSpanAligner;
  onLog?: (msg: string) => void;
}): Promise<{
  tier1Synced: number;
  aiSynced: number;
  localFallbackSynced: number;
  failedRows: number[];
}> {
  const stats = {
    tier1Synced: 0,
    aiSynced: 0,
    localFallbackSynced: 0,
    failedRows: [] as number[],
  };
  if (!opts.tbl) return stats;

  interface PendingAiPara {
    id: number;
    rowIdx1Based: number;
    p3: XmlElement;
    enText: string;
    enSpans: StyleSpan[];
    tgText: string;
    enTagged: string;
  }

  const pendingAi: PendingAiPara[] = [];
  let nextId = 1;
  const trs = childElements(opts.tbl, "tr");

  trs.forEach((tr, rowIdx) => {
    const tcs = childElements(tr, "tc");
    if (tcs.length < 3) return;
    const p2List = childElements(tcs[1], "p");
    const p3List = childElements(tcs[2], "p");
    if (p2List.length === 0 || p3List.length === 0) return;

    // Pair paragraphs 1-to-1 when counts match, otherwise pair each p3 against combined/proportional p2
    for (let pIdx = 0; pIdx < p3List.length; pIdx += 1) {
      const p3 = p3List[pIdx];
      const tgText = getParagraphPlainText(p3);
      if (!tgText.trim()) continue;

      const p2 =
        p2List.length === p3List.length
          ? p2List[pIdx]
          : p2List[Math.min(p2List.length - 1, Math.floor((pIdx * p2List.length) / p3List.length))];
      const { text: enText, spans: enSpans } = extractParagraphCharStyles(p2, opts.syncRed);

      // If Col 2 has zero blue/red/bold, strip any stray blue/red/bold on Col 3 deterministically
      if (enSpans.length === 0) {
        applyStyleSpansToParagraph(p3, [], opts.syncRed);
        continue;
      }

      const detSpans = tryDeterministicParagraphSync(enText, enSpans, tgText);
      if (detSpans !== null) {
        applyStyleSpansToParagraph(p3, detSpans, opts.syncRed);
        stats.tier1Synced += 1;
        continue;
      }

      // Queue for AI or offline local alignment
      pendingAi.push({
        id: nextId++,
        rowIdx1Based: rowIdx + 1,
        p3,
        enText,
        enSpans,
        tgText,
        enTagged: buildTaggedEnglishForAi(enText, enSpans),
      });
    }
  });

  if (pendingAi.length === 0) return stats;

  let aiResults = new Map<number, string>();
  if (opts.enableAiCol3 && opts.aiAlignSpans) {
    try {
      aiResults = await opts.aiAlignSpans(
        pendingAi.map((item) => ({
          id: item.id,
          enTagged: item.enTagged,
          targetPlain: item.tgText,
          langCode: opts.langCode,
          syncRed: opts.syncRed,
        })),
      );
    } catch (err) {
      opts.onLog?.(
        `   ⚠️ AI 局部蓝字/加粗对齐回退至本地算法：${err instanceof Error ? err.message : String(err)}`,
      );
    }
  }

  for (const item of pendingAi) {
    const aiTagged = aiResults.get(item.id);
    if (aiTagged) {
      const parsed = parseAiTaggedTargetSpans(aiTagged, item.tgText, opts.syncRed);
      if (parsed) {
        applyStyleSpansToParagraph(item.p3, parsed, opts.syncRed);
        stats.aiSynced += 1;
        continue;
      }
    }
    const localSpans = localAlignCol3Spans(item.enText, item.enSpans, item.tgText);
    applyStyleSpansToParagraph(item.p3, localSpans, opts.syncRed);
    stats.localFallbackSynced += 1;
    if (opts.enableAiCol3 && opts.aiAlignSpans) {
      stats.failedRows.push(item.rowIdx1Based);
    }
  }

  return stats;
}

// ---------------- 6. Multilingual Typography, Citation Sizing & 3-Column Equal-Height Width Balancing ----------------

const STANDALONE_CITATION_KEYWORDS_RE =
  /(?:《[^》]+》|摘自|The Word|La Parole|A Palavra|La Palabra|Das Wort|La Parola|Слово|말씀|พระวจนะ|Lời|Firman|Txoj Lus|Ang Salita|Słowo|Riječ|Het Woord|Cuvântul|\b(?:Gen|Exod|Lev|Num|Deut|Josh|Judg|Ruth|Sam|Kgs|Chr|Ezra|Neh|Esth|Job|Ps|Psa|Prov|Eccl|Song|Isa|Jer|Lam|Ezek|Dan|Hos|Joel|Amos|Obad|Jonah|Mic|Nah|Hab|Zeph|Hag|Zech|Mal|Matt|Mark|Luke|John|Acts|Rom|Cor|Gal|Eph|Phil|Col|Thess|Tim|Titus|Phlm|Heb|Jas|Pet|Jude|Rev)\.?\s*\d+\s*[:：]\s*\d+)/i;

export function findPostQuoteCitationSpans(text: string): Array<[number, number]> {
  const spans: Array<[number, number]> = [];
  if (!text) return spans;

  const parens = findTopLevelParens(text);
  for (const p of parens) {
    const len = p.outerEnd - p.outerStart;
    if (len < 4 || len > 260) continue;
    const grp = text.slice(p.outerStart, p.outerEnd);
    const before = text.slice(0, p.outerStart);
    const after = text.slice(p.outerEnd);

    if (/[”»"“«」』]\s*$/.test(before)) {
      if (STANDALONE_CITATION_KEYWORDS_RE.test(grp) || /\d+\s*[:：]\s*\d+/.test(grp)) {
        spans.push([p.outerStart, p.outerEnd]);
        continue;
      }
    }
    if (/^\s*[.。։]?\s*$/.test(after) && len >= 5 && STANDALONE_CITATION_KEYWORDS_RE.test(grp)) {
      spans.push([p.outerStart, p.outerEnd]);
    }
  }
  return spans;
}

export type CitationHintsMap = Map<number, boolean[]>;

export function captureTableCitationHints(tbl: XmlElement | undefined): CitationHintsMap {
  const map: CitationHintsMap = new Map();
  if (!tbl) return map;

  childElements(tbl, "tr").forEach((tr, rowIdx) => {
    const tcs = childElements(tr, "tc");
    if (tcs.length < 2) return;
    const p1s = childElements(tcs[0], "p");
    const p2s = childElements(tcs[1], "p");
    const maxLen = Math.max(p1s.length, p2s.length);
    const flags: boolean[] = [];

    for (let i = 0; i < maxLen; i += 1) {
      let hasCit = false;
      for (const p of [p1s[i], p2s[i]]) {
        if (!p) continue;
        const tx = getParagraphPlainText(p);
        if (findPostQuoteCitationSpans(tx).length > 0) {
          hasCit = true;
          break;
        }
        // Check if original DOCX already marked trailing run with sz=21 (10.5pt)
        for (const r of childElements(p, "r")) {
          const rPr = findFirstChild(r, "rPr");
          const sz = rPr ? findFirstChild(rPr, "sz") : undefined;
          if (sz && getAttr(sz, "w:val") === "21" && /[（(].+[)）]/.test(getParagraphPlainText(r))) {
            hasCit = true;
            break;
          }
        }
      }
      flags.push(hasCit);
    }
    map.set(rowIdx, flags);
  });
  return map;
}

function findCol3CitationSpansWithHints(
  text: string,
  hasSourceCitationHint: boolean,
): Array<[number, number]> {
  const direct = findPostQuoteCitationSpans(text);
  if (direct.length > 0 || !hasSourceCitationHint) return direct;

  // When Col 1 / Col 2 explicitly had a citation at this paragraph index, match any post-quote or paragraph-end balanced parenthetical in Col 3
  const spans: Array<[number, number]> = [];
  const parens = findTopLevelParens(text);
  for (const p of parens) {
    const len = p.outerEnd - p.outerStart;
    if (len < 4 || len > 260) continue;
    const before = text.slice(0, p.outerStart);
    if (/[”»"“«」』]\s*$/.test(before)) {
      spans.push([p.outerStart, p.outerEnd]);
    }
  }
  if (spans.length === 0 && parens.length > 0) {
    const last = parens[parens.length - 1];
    const len = last.outerEnd - last.outerStart;
    if (len >= 6 && len <= 260 && /^\s*[.。։]?\s*$/.test(text.slice(last.outerEnd))) {
      spans.push([last.outerStart, last.outerEnd]);
    }
  }
  return spans;
}

function isHeadingParagraphForSizing(
  rowIdx: number,
  p: XmlElement,
  col1PeerText: string,
): boolean {
  const tx = getParagraphPlainText(p).trim();
  if (!tx) return false;
  if (rowIdx === 0 && tx.length <= 140) return true;
  if (
    col1PeerText.length <= 55 &&
    /^(?:[一二三四五六七八九十百]+[、.．]|[（(][一二三四五六七八九十0-9]+[)）]|\d{1,2}[、.．]\s*\S|第[一二三四五六七八九十0-9]+[部分篇章节课条]|问题\s*\d+)/.test(
      col1PeerText,
    ) &&
    !/[。！？]$/.test(col1PeerText)
  ) {
    // Verify entire paragraph is uniformly bold/blue heading rather than long body paragraph
    if (tx.length <= 160) return true;
  }
  return false;
}

function applyRunFontAndSize(
  r: XmlElement,
  fontName: string,
  eastAsianFont: string,
  szHalfPt: number,
  unbold = false,
): void {
  let rPr = findFirstChild(r, "rPr");
  if (!rPr) {
    rPr = el("w:rPr");
    r.children.unshift(rPr);
  }
  if (fontName) {
    const rf = upsertOrderedChild(rPr, "w:rFonts", RPR_TAG_ORDER);
    rf.attrs = [
      ["w:ascii", fontName],
      ["w:hAnsi", fontName],
      ["w:eastAsian", eastAsianFont || fontName],
      ["w:cs", fontName],
    ];
  }
  const szStr = String(szHalfPt);
  const szEl = upsertOrderedChild(rPr, "w:sz", RPR_TAG_ORDER);
  szEl.attrs = [["w:val", szStr]];
  const szCsEl = upsertOrderedChild(rPr, "w:szCs", RPR_TAG_ORDER);
  szCsEl.attrs = [["w:val", szStr]];

  if (unbold) {
    rPr.children = rPr.children.filter(
      (c) => !(c.kind === "element" && (localTag(c.tag) === "b" || localTag(c.tag) === "bCs")),
    );
  }
  sortElementChildrenByOrder(rPr, RPR_TAG_ORDER);
}

interface Col2PeerParaStyle {
  jc: string;
  firstLine: string;
  firstLineChars: string;
  domSz: number;
}

function getParagraphDominantRunSz(p: XmlElement, defaultBodySz = 24): number {
  const pText = getParagraphPlainText(p);
  const inlineCits = findPostQuoteCitationSpans(pText);
  const weights = new Map<number, number>();
  let pos = 0;

  const walk = (container: XmlElement) => {
    for (const ch of container.children) {
      if (ch.kind !== "element") continue;
      if (localTag(ch.tag) === "hyperlink") {
        walk(ch);
        continue;
      }
      if (localTag(ch.tag) !== "r") continue;
      const rText = findAllDescendants(ch, "t")
        .map((t) => getElementDirectText(t))
        .join("");
      const rStart = pos;
      pos += rText.length;
      if (!rText) continue;

      const rPr = findFirstChild(ch, "rPr");
      const szEl = rPr ? findFirstChild(rPr, "sz") : undefined;
      const parsed = szEl ? Number.parseInt(getAttr(szEl, "w:val") ?? "", 10) : 0;
      const effSz = Number.isFinite(parsed) && parsed > 0 ? parsed : defaultBodySz;

      let nonCitChars = 0;
      for (let i = 0; i < rText.length; i += 1) {
        if (/\s/.test(rText[i])) continue;
        const abs = rStart + i;
        if (inlineCits.some(([cs, ce]) => cs <= abs && abs < ce)) continue;
        nonCitChars += 1;
      }
      if (nonCitChars > 0) {
        weights.set(effSz, (weights.get(effSz) ?? 0) + nonCitChars);
      }
    }
  };
  walk(p);

  let bestSz = 0;
  let bestWeight = 0;
  for (const [sz, w] of weights.entries()) {
    if (w > bestWeight) {
      bestWeight = w;
      bestSz = sz;
    }
  }
  return bestSz;
}

function snapshotCol2ParaStyle(p2: XmlElement): Col2PeerParaStyle {
  const pPr = findFirstChild(p2, "pPr");
  const jcEl = pPr ? findFirstChild(pPr, "jc") : undefined;
  const indEl = pPr ? findFirstChild(pPr, "ind") : undefined;
  return {
    jc: (jcEl ? getAttr(jcEl, "w:val") : "")?.trim() ?? "",
    firstLine: (indEl ? getAttr(indEl, "w:firstLine") : "")?.trim() ?? "",
    firstLineChars: (indEl ? getAttr(indEl, "w:firstLineChars") : "")?.trim() ?? "",
    domSz: getParagraphDominantRunSz(p2, 24),
  };
}

export function enforceTableSpacingAndTypography(opts: {
  tbl: XmlElement | undefined;
  langCode: string;
  langTypo: ResolvedPartMergeTypography;
  citationHintsMap: CitationHintsMap;
}): number {
  let citationCount = 0;
  if (!opts.tbl) return 0;

  const isRtl = RTL_LANG_CODES.has((opts.langCode || "").toUpperCase());
  const lineStr = String(opts.langTypo.lineDxa || 400);

  childElements(opts.tbl, "tr").forEach((tr, rowIdx) => {
    const tcs = childElements(tr, "tc");
    const rowHints = opts.citationHintsMap.get(rowIdx) ?? [];
    const col1Paras = tcs[0] ? childElements(tcs[0], "p") : [];
    const col2Paras = tcs[1] ? childElements(tcs[1], "p") : [];
    const col2Snapshots = col2Paras.map((p2) => snapshotCol2ParaStyle(p2));

    tcs.forEach((tc, colIdx) => {
      // Cell vertical align top & clean margins
      let tcPr = findFirstChild(tc, "tcPr");
      if (!tcPr) {
        tcPr = el("w:tcPr");
        tc.children.unshift(tcPr);
      }
      const vAlign = upsertOrderedChild(tcPr, "w:vAlign", TCPR_TAG_ORDER);
      vAlign.attrs = [["w:val", "top"]];
      sortElementChildrenByOrder(tcPr, TCPR_TAG_ORDER);

      const fontName =
        colIdx === 0
          ? "宋体"
          : colIdx === 1
            ? "Georgia"
            : opts.langTypo.font;
      const eastAsianFont =
        colIdx === 0
          ? "宋体"
          : colIdx === 1
            ? "宋体"
            : opts.langTypo.font;
      const titleSz = colIdx === 2 ? opts.langTypo.titleSz : 28;
      const bodySz = colIdx === 2 ? opts.langTypo.bodySz : 24;
      const citSz = colIdx === 2 ? opts.langTypo.citationSz : 21;

      const paras = childElements(tc, "p");
      paras.forEach((p, pIdx) => {
        const selfDomSz = colIdx < 2 ? getParagraphDominantRunSz(p, 24) : 0;
        const peer2 =
          col2Snapshots.length > 0
            ? col2Snapshots[Math.min(pIdx, col2Snapshots.length - 1)]
            : undefined;

        let pPr = findFirstChild(p, "pPr");
        if (!pPr) {
          pPr = el("w:pPr");
          p.children.unshift(pPr);
        }

        // Exact line spacing (default 400 dxa = 20pt), before=0, after=0
        const spEl = upsertOrderedChild(pPr, "w:spacing", PPR_TAG_ORDER);
        spEl.attrs = [
          ["w:before", "0"],
          ["w:after", "0"],
          ["w:line", lineStr],
          ["w:lineRule", "exact"],
        ];

        if (colIdx < 2) {
          // Col 1 & Col 2: preserve existing w:firstLine / w:firstLineChars, strip stray left/right/start/end/hanging
          const existingInd = findFirstChild(pPr, "ind");
          if (existingInd) {
            const keptAttrs = existingInd.attrs.filter(([k, v]) => {
              const lk = localTag(k);
              return (lk === "firstLine" || lk === "firstLineChars") && v.trim() !== "" && v.trim() !== "0";
            });
            if (keptAttrs.length > 0) {
              existingInd.attrs = keptAttrs;
            } else {
              pPr.children = pPr.children.filter((c) => c !== existingInd);
            }
          }
        } else {
          // Col 3: mirror peer Col 2 alignment (w:jc) and first-line indent (w:ind)
          let targetJc = peer2?.jc ?? "";
          if (isRtl) {
            if (targetJc === "left" || targetJc === "start") targetJc = "right";
            else if (targetJc === "right" || targetJc === "end") targetJc = "left";
            else if (!targetJc) targetJc = "right";
          }
          if (targetJc) {
            const jcEl = upsertOrderedChild(pPr, "w:jc", PPR_TAG_ORDER);
            jcEl.attrs = [["w:val", targetJc]];
          } else {
            pPr.children = pPr.children.filter(
              (c) => !(c.kind === "element" && localTag(c.tag) === "jc"),
            );
          }

          pPr.children = pPr.children.filter(
            (c) => !(c.kind === "element" && localTag(c.tag) === "ind"),
          );
          if (targetJc !== "center" && peer2) {
            const indAttrs: Array<[string, string]> = [];
            if (peer2.firstLine && peer2.firstLine !== "0") {
              indAttrs.push(["w:firstLine", peer2.firstLine]);
            }
            if (peer2.firstLineChars && peer2.firstLineChars !== "0") {
              indAttrs.push(["w:firstLineChars", peer2.firstLineChars]);
            }
            if (indAttrs.length > 0) {
              const indEl = upsertOrderedChild(pPr, "w:ind", PPR_TAG_ORDER);
              indEl.attrs = indAttrs;
            }
          }

          if (isRtl) {
            upsertOrderedChild(pPr, "w:bidi", PPR_TAG_ORDER);
          }
        }
        sortElementChildrenByOrder(pPr, PPR_TAG_ORDER);

        const col1Peer = col1Paras[pIdx] ? getParagraphPlainText(col1Paras[pIdx]).trim() : "";
        const isHeading = isHeadingParagraphForSizing(rowIdx, p, col1Peer);
        const refDomSz = colIdx === 2 ? (peer2?.domSz ?? 0) : selfDomSz;
        let baseSz = bodySz;
        let baseUnbold = false;
        if (refDomSz >= 27 || isHeading) {
          baseSz = titleSz;
        } else if (refDomSz > 0 && refDomSz <= 22) {
          baseSz = citSz;
          baseUnbold = true;
        }

        const pText = getParagraphPlainText(p);
        const citSpans =
          colIdx === 2
            ? findCol3CitationSpansWithHints(
                pText,
                Boolean(rowHints[Math.min(pIdx, Math.max(0, rowHints.length - 1))]),
              )
            : findPostQuoteCitationSpans(pText);

        if (citSpans.length > 0) {
          const cuts: number[] = [];
          for (const [cs, ce] of citSpans) cuts.push(cs, ce);
          splitParagraphRunsAtOffsets(p, cuts);
          citationCount += citSpans.length;
        }

        let pos = 0;
        const styleRunsIn = (container: XmlElement) => {
          for (const ch of container.children) {
            if (ch.kind !== "element") continue;
            if (localTag(ch.tag) === "hyperlink") {
              styleRunsIn(ch);
              continue;
            }
            if (localTag(ch.tag) !== "r") continue;
            const rText = findAllDescendants(ch, "t")
              .map((t) => getElementDirectText(t))
              .join("");
            const mid = pos + rText.length / 2;
            pos += rText.length;

            const inCit =
              rText.length > 0 && citSpans.some(([cs, ce]) => cs <= mid && mid < ce);
            applyRunFontAndSize(
              ch,
              fontName,
              eastAsianFont,
              inCit ? citSz : baseSz,
              inCit || baseUnbold,
            );
          }
        };
        styleRunsIn(p);
      });
    });
  });

  return citationCount;
}

function estimateCharVisualWidthDxa(ch: string, szHalfPt: number): number {
  const pt = szHalfPt / 2;
  const fullEmDxa = pt * 20;
  const cp = ch.codePointAt(0) ?? 0;
  if (ch === " ") return fullEmDxa * 0.28;
  // CJK Unified Ideographs, Hangul, Kana, Fullwidth punctuation
  if (
    (cp >= 0x2e80 && cp <= 0x9fff) ||
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xff00 && cp <= 0xff60)
  ) {
    return fullEmDxa * 1.0;
  }
  // Thai / Lao combining vowels & tone marks occupy 0 horizontal advance!
  if (
    (cp >= 0x0e34 && cp <= 0x0e3a) ||
    (cp >= 0x0e47 && cp <= 0x0e4e) ||
    (cp >= 0x0eb4 && cp <= 0x0ebc) ||
    (cp >= 0x0ec8 && cp <= 0x0ecd)
  ) {
    return 0;
  }
  // Thai / Lao base glyphs (Angsana New is condensed ~0.42 em)
  if (cp >= 0x0e00 && cp <= 0x0eff) {
    return fullEmDxa * 0.43;
  }
  // Myanmar / Khmer / Indic
  if (cp >= 0x0900 && cp <= 0x109f) {
    return fullEmDxa * 0.52;
  }
  if (cp >= 0x1780 && cp <= 0x17ff) {
    return fullEmDxa * 0.54;
  }
  // Cyrillic / Greek tend slightly wider than Latin
  if (cp >= 0x0370 && cp <= 0x052f) {
    return fullEmDxa * 0.56;
  }
  if (/[A-ZMW]/.test(ch)) return fullEmDxa * 0.65;
  if (/[il1.,;:'"|!()]/.test(ch)) return fullEmDxa * 0.30;
  return fullEmDxa * 0.51;
}

function estimateCellVisualDxaPerParagraph(tc: XmlElement, defaultSz: number): number[] {
  const out: number[] = [];
  for (const p of childElements(tc, "p")) {
    const tx = getParagraphPlainText(p);
    if (!tx.trim()) {
      out.push(0);
      continue;
    }
    let dxa = 0;
    for (const ch of tx) {
      dxa += estimateCharVisualWidthDxa(ch, defaultSz);
    }
    // Slight word-wrap raggedness factor for space-delimited scripts vs CJK
    const hasSpaces = tx.includes(" ");
    out.push(hasSpaces ? dxa * 1.09 : dxa * 1.02);
  }
  return out.length > 0 ? out : [0];
}

export function balanceThreeColumnWidths(
  docRoot: XmlElement,
  tbl: XmlElement | undefined,
  langTypo: ResolvedPartMergeTypography,
): [number, number, number] {
  if (!tbl) return [4300, 5135, 5135];

  const body = findFirstChild(docRoot, "body");
  const sectPr = body ? findFirstChild(body, "sectPr") : undefined;
  const pgSz = sectPr ? findFirstChild(sectPr, "pgSz") : undefined;
  const pgMar = sectPr ? findFirstChild(sectPr, "pgMar") : undefined;

  const pageW = Number.parseInt((pgSz && getAttr(pgSz, "w:w")) || "16838", 10) || 16838;
  const leftM = Number.parseInt((pgMar && getAttr(pgMar, "w:left")) || "1134", 10) || 1134;
  const rightM = Number.parseInt((pgMar && getAttr(pgMar, "w:right")) || "1134", 10) || 1134;
  const totalW = Math.max(9000, pageW - leftM - rightM); // 14570 dxa on standard Landscape A4

  const padDxa = 216; // 108 left + 108 right cell padding
  const rowMetrics: Array<[number[], number[], number[]]> = [];
  for (const tr of childElements(tbl, "tr")) {
    const tcs = childElements(tr, "tc");
    if (tcs.length < 3 || isAllEmptyRow(tr)) continue;
    rowMetrics.push([
      estimateCellVisualDxaPerParagraph(tcs[0], 24),
      estimateCellVisualDxaPerParagraph(tcs[1], 24),
      estimateCellVisualDxaPerParagraph(tcs[2], langTypo.bodySz || 24),
    ]);
  }

  let bestW: [number, number, number] = [
    Math.round(totalW * 0.27),
    Math.round(totalW * 0.365),
    totalW - Math.round(totalW * 0.27) - Math.round(totalW * 0.365),
  ];

  if (rowMetrics.length > 0) {
    const minColW = Math.round(totalW * 0.19);
    const maxColW = Math.round(totalW * 0.50);

    const scoreWidths = (w1: number, w2: number, w3: number): number => {
      const eff1 = Math.max(800, w1 - padDxa);
      const eff2 = Math.max(800, w2 - padDxa);
      const eff3 = Math.max(800, w3 - padDxa);
      let cost = 0;
      for (const [m1, m2, m3] of rowMetrics) {
        const lines1 = m1.reduce((acc, d) => acc + Math.max(1, Math.ceil(d / eff1)), 0);
        const lines2 = m2.reduce((acc, d) => acc + Math.max(1, Math.ceil(d / eff2)), 0);
        const lines3 = m3.reduce((acc, d) => acc + Math.max(1, Math.ceil(d / eff3)), 0);
        const maxL = Math.max(lines1, lines2, lines3);
        const meanL = (lines1 + lines2 + lines3) / 3;
        const variance =
          (lines1 - meanL) ** 2 + (lines2 - meanL) ** 2 + (lines3 - meanL) ** 2;
        cost += maxL * 1.4 + variance * 2.2;
      }
      return cost;
    };

    let bestScore = Number.POSITIVE_INFINITY;
    const stepCoarse = 240;
    for (let w1 = minColW; w1 <= maxColW; w1 += stepCoarse) {
      for (let w2 = minColW; w2 <= maxColW; w2 += stepCoarse) {
        const w3 = totalW - w1 - w2;
        if (w3 < minColW || w3 > maxColW) continue;
        const sc = scoreWidths(w1, w2, w3);
        if (sc < bestScore) {
          bestScore = sc;
          bestW = [w1, w2, w3];
        }
      }
    }

    // Fine 40-dxa refinement around coarse optimum
    const [c1, c2] = bestW;
    for (let w1 = Math.max(minColW, c1 - 240); w1 <= Math.min(maxColW, c1 + 240); w1 += 40) {
      for (let w2 = Math.max(minColW, c2 - 240); w2 <= Math.min(maxColW, c2 + 240); w2 += 40) {
        const w3 = totalW - w1 - w2;
        if (w3 < minColW || w3 > maxColW) continue;
        const sc = scoreWidths(w1, w2, w3);
        if (sc < bestScore) {
          bestScore = sc;
          bestW = [w1, w2, w3];
        }
      }
    }
  }

  // Apply tblPr, tblGrid, and cell tcW
  let tblPr = findFirstChild(tbl, "tblPr");
  if (!tblPr) {
    tblPr = el("w:tblPr");
    tbl.children.unshift(tblPr);
  }
  const tblW = upsertOrderedChild(tblPr, "w:tblW", TBLPR_TAG_ORDER);
  tblW.attrs = [
    ["w:w", String(totalW)],
    ["w:type", "dxa"],
  ];
  const tblInd = upsertOrderedChild(tblPr, "w:tblInd", TBLPR_TAG_ORDER);
  tblInd.attrs = [
    ["w:w", "0"],
    ["w:type", "dxa"],
  ];
  const tblLayout = upsertOrderedChild(tblPr, "w:tblLayout", TBLPR_TAG_ORDER);
  tblLayout.attrs = [["w:type", "fixed"]];

  const tblBorders = upsertOrderedChild(tblPr, "w:tblBorders", TBLPR_TAG_ORDER);
  const borderAttrs: Array<[string, string]> = [
    ["w:val", "single"],
    ["w:sz", "4"],
    ["w:space", "0"],
    ["w:color", "000000"],
  ];
  tblBorders.children = [
    el("w:top", borderAttrs),
    el("w:left", borderAttrs),
    el("w:bottom", borderAttrs),
    el("w:right", borderAttrs),
    el("w:insideH", borderAttrs),
    el("w:insideV", borderAttrs),
  ];

  const tblCellMar = upsertOrderedChild(tblPr, "w:tblCellMar", TBLPR_TAG_ORDER);
  tblCellMar.children = [
    el("w:top", [["w:w", "57"], ["w:type", "dxa"]]),
    el("w:left", [["w:w", "108"], ["w:type", "dxa"]]),
    el("w:bottom", [["w:w", "57"], ["w:type", "dxa"]]),
    el("w:right", [["w:w", "108"], ["w:type", "dxa"]]),
  ];
  sortElementChildrenByOrder(tblPr, TBLPR_TAG_ORDER);

  let tblGrid = findFirstChild(tbl, "tblGrid");
  if (!tblGrid) {
    tblGrid = el("w:tblGrid");
    const prIdx = tbl.children.indexOf(tblPr);
    tbl.children.splice(prIdx + 1, 0, tblGrid);
  }
  tblGrid.children = bestW.map((w) => el("w:gridCol", [["w:w", String(w)]]));

  for (const tr of childElements(tbl, "tr")) {
    const tcs = childElements(tr, "tc");
    for (let i = 0; i < Math.min(3, tcs.length); i += 1) {
      let tcPr = findFirstChild(tcs[i], "tcPr");
      if (!tcPr) {
        tcPr = el("w:tcPr");
        tcs[i].children.unshift(tcPr);
      }
      const tcW = upsertOrderedChild(tcPr, "w:tcW", TCPR_TAG_ORDER);
      tcW.attrs = [
        ["w:w", String(bestW[i])],
        ["w:type", "dxa"],
      ];
      sortElementChildrenByOrder(tcPr, TCPR_TAG_ORDER);
    }
  }

  return bestW;
}

// ---------------- 7. 3-Type Smart Comment Extraction, Verification & Clean DOCX Packaging ----------------

function loadCommentsDict(entries: Map<string, Uint8Array>): Map<string, RawCommentInfo> {
  const dict = new Map<string, RawCommentInfo>();
  const cmtBytes = entries.get("word/comments.xml");
  if (!cmtBytes) return dict;
  try {
    const root = parseSafeOoxml(cmtBytes);
    for (const cEl of childElements(root, "comment")) {
      const id = (getAttr(cEl, "w:id") ?? "").trim();
      if (!id) continue;
      const text = childElements(cEl, "p")
        .map((p) => getParagraphPlainText(p))
        .join("\n")
        .trim();
      dict.set(id, {
        id,
        author: getAttr(cEl, "w:author") ?? "Reviewer",
        date: getAttr(cEl, "w:date") ?? "",
        text,
        xmlEl: cloneXmlElement(cEl),
      });
    }
  } catch {
    // ignore malformed comments.xml
  }
  return dict;
}

export function extractTableCommentRecords(
  tbl: XmlElement | undefined,
  commentsDict: Map<string, RawCommentInfo>,
): ExtractedTableComment[] {
  const records: ExtractedTableComment[] = [];
  if (!tbl || commentsDict.size === 0) return records;

  const seenCids = new Set<string>();
  childElements(tbl, "tr").forEach((tr, rowIdx) => {
    childElements(tr, "tc").forEach((tc, colIdx) => {
      childElements(tc, "p").forEach((p, pIdx) => {
        // Walk paragraph tracking active commentRangeStart -> text -> commentRangeEnd
        const activeAnchors = new Map<string, string>();
        const hitOrder: string[] = [];

        const walkP = (node: XmlElement) => {
          for (const ch of node.children) {
            if (ch.kind !== "element") continue;
            const lt = localTag(ch.tag);
            if (lt === "commentRangeStart") {
              const cid = (getAttr(ch, "w:id") ?? "").trim();
              if (cid && commentsDict.has(cid)) {
                if (!activeAnchors.has(cid)) activeAnchors.set(cid, "");
                if (!hitOrder.includes(cid)) hitOrder.push(cid);
              }
            } else if (lt === "commentRangeEnd") {
              // keep accumulated anchor text
            } else if (lt === "commentReference") {
              const cid = (getAttr(ch, "w:id") ?? "").trim();
              if (cid && commentsDict.has(cid) && !hitOrder.includes(cid)) {
                hitOrder.push(cid);
              }
            } else if (lt === "t") {
              const tx = getElementDirectText(ch);
              for (const [cid, prev] of activeAnchors.entries()) {
                activeAnchors.set(cid, prev + tx);
              }
            } else {
              walkP(ch);
            }
          }
        };
        walkP(p);

        for (const cid of hitOrder) {
          if (seenCids.has(cid)) continue;
          seenCids.add(cid);
          const info = commentsDict.get(cid)!;
          records.push({
            cid,
            rowIdx,
            colIdx,
            pIdx,
            author: info.author,
            date: info.date,
            text: info.text,
            anchorText: (activeAnchors.get(cid) ?? "").trim(),
            xmlEl: cloneXmlElement(info.xmlEl),
          });
        }
      });
    });
  });

  return records;
}

function normVerifyText(s: string): string {
  return (s || "")
    .normalize("NFKC")
    .replace(/[\s\u3000"“”'‘’«»„「」『』.,!?;:，。！？；：、()（）[\]【】—–\-_]+/g, "")
    .toLowerCase();
}

const EDITORIAL_ALERT_RE =
  /(?:修改|改成|改为|漏翻|错翻|不通|语病|核实|疑问|确认|不对|有误|wrong|incorrect|check\b|fix\b|change\s+to|mistranslat|missing|\?\?)/i;
const TYPE2_EXCERPT_RE =
  /(?:please\s+extract|extract\s+from|official\s+(?:translation|version)|请摘录|请核对摘录|官网译文|标准译文)/i;
const TYPE3_CONSISTENT_ABOVE_RE =
  /(?:consistent\s+with\s+(?:the\s+)?above|same\s+as\s+above|keep\s+consistent|与上文一致|同上文|同前文|保持一致)/i;

function isCommentVerifiedConsistentAndRemovable(
  rec: ExtractedTableComment,
  col2ParaText: string,
  col3ParaText: string,
  priorPairs: Array<{ enNorm: string; tgNorm: string }>,
): boolean {
  const cText = (rec.text || "").trim();
  if (!cText) return true;
  if (EDITORIAL_ALERT_RE.test(cText)) return false;

  const col3Norm = normVerifyText(col3ParaText);
  const col2Norm = normVerifyText(col2ParaText);

  // Type ③: "Please keep consistent with above / 与上文一致"
  if (TYPE3_CONSISTENT_ABOVE_RE.test(cText)) {
    if (!col2Norm || !col3Norm) return false;
    for (let i = priorPairs.length - 1; i >= 0; i -= 1) {
      const prev = priorPairs[i];
      if (!prev.enNorm || !prev.tgNorm) continue;
      if (
        prev.enNorm === col2Norm ||
        (col2Norm.length >= 18 && (prev.enNorm.includes(col2Norm) || col2Norm.includes(prev.enNorm)))
      ) {
        if (
          prev.tgNorm === col3Norm ||
          (prev.tgNorm.length >= 15 &&
            (col3Norm.includes(prev.tgNorm) || prev.tgNorm.includes(col3Norm)))
        ) {
          return true;
        }
      }
    }
    return false;
  }

  // Strip Type ② instruction prefix if present ("Please extract from official translation: ...")
  let candidateQuote = cText;
  if (TYPE2_EXCERPT_RE.test(cText)) {
    const colonIdx = cText.search(/[:：\n]/);
    if (colonIdx >= 0 && colonIdx + 1 < cText.length) {
      candidateQuote = cText.slice(colonIdx + 1).trim();
    } else {
      return false;
    }
  }

  // Strip trailing parenthetical citation in comment before comparing against Col 3
  const cits = findPostQuoteCitationSpans(candidateQuote);
  let quoteBody = candidateQuote;
  if (cits.length > 0) {
    const [firstCitStart] = cits[0];
    if (firstCitStart > 8) {
      quoteBody = candidateQuote.slice(0, firstCitStart).trim();
    }
  }

  const candNorm = normVerifyText(quoteBody);
  if (candNorm.length < 10) return false;

  // Type ① / Type ② with quote payload: if Col 3 paragraph contains the normalized quote verbatim, verified consistent!
  if (col3Norm.includes(candNorm)) {
    return true;
  }
  return false;
}

function newCommentsRoot(): XmlElement {
  return el("w:comments", [
    ["xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"],
    ["xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"],
  ]);
}

export function verifyAndRetainFellowshipComments(opts: {
  tbl: XmlElement | undefined;
  commentRecords: ExtractedTableComment[];
  priorDocParaPairs: Array<{ enNorm: string; tgNorm: string }>;
  nextCidStart: number;
}): {
  commentsRoot: XmlElement | null;
  verifiedDeletedCount: number;
  retainedCount: number;
  retainedRows1Based: number[];
  updatedPriorPairs: Array<{ enNorm: string; tgNorm: string }>;
  nextCid: number;
} {
  const trs = opts.tbl ? childElements(opts.tbl, "tr") : [];
  const updatedPairs = [...opts.priorDocParaPairs];

  // Build row-by-row lookup & incremental priorPairs
  const byRow = new Map<number, ExtractedTableComment[]>();
  for (const r of opts.commentRecords) {
    const arr = byRow.get(r.rowIdx) ?? [];
    arr.push(r);
    byRow.set(r.rowIdx, arr);
  }

  let verifiedDeletedCount = 0;
  let retainedCount = 0;
  const retainedRowsSet = new Set<number>();
  let nextCid = opts.nextCidStart;
  const cmtsRoot = newCommentsRoot();

  trs.forEach((tr, rIdx) => {
    const tcs = childElements(tr, "tc");
    const p2s = tcs[1] ? childElements(tcs[1], "p") : [];
    const p3s = tcs[2] ? childElements(tcs[2], "p") : [];

    const rowCmts = byRow.get(rIdx) ?? [];
    for (const rec of rowCmts) {
      const p2 = p2s[Math.min(rec.pIdx, Math.max(0, p2s.length - 1))];
      const p3 = p3s[Math.min(rec.pIdx, Math.max(0, p3s.length - 1))];
      const c2Text = p2 ? getParagraphPlainText(p2) : "";
      const c3Text = p3 ? getParagraphPlainText(p3) : "";

      if (isCommentVerifiedConsistentAndRemovable(rec, c2Text, c3Text, updatedPairs)) {
        verifiedDeletedCount += 1;
        continue;
      }

      // Retain comment and re-anchor cleanly on target paragraph in table
      const targetTc = tcs[Math.min(rec.colIdx, Math.max(0, tcs.length - 1))];
      const targetPs = targetTc ? childElements(targetTc, "p") : [];
      const targetP = targetPs[Math.min(rec.pIdx, Math.max(0, targetPs.length - 1))];
      if (!targetP) continue;

      const newId = String(nextCid++);
      const cClone = cloneXmlElement(rec.xmlEl);
      setAttr(cClone, "w:id", newId);
      cmtsRoot.children.push(cClone);

      const pPrIdx = targetP.children.findIndex(
        (c) => c.kind === "element" && localTag(c.tag) === "pPr",
      );
      const insertStart = pPrIdx >= 0 ? pPrIdx + 1 : 0;
      targetP.children.splice(
        insertStart,
        0,
        el("w:commentRangeStart", [["w:id", newId]]),
      );
      targetP.children.push(
        el("w:commentRangeEnd", [["w:id", newId]]),
        el("w:r", [], [el("w:commentReference", [["w:id", newId]])]),
      );

      retainedCount += 1;
      retainedRowsSet.add(rIdx + 1);
    }

    // Record row pairs into priorPairs for subsequent "consistent with above" checks
    const pairLen = Math.min(p2s.length, p3s.length);
    for (let k = 0; k < pairLen; k += 1) {
      const enNorm = normVerifyText(getParagraphPlainText(p2s[k]));
      const tgNorm = normVerifyText(getParagraphPlainText(p3s[k]));
      if (enNorm && tgNorm) {
        updatedPairs.push({ enNorm, tgNorm });
      }
    }
  });

  return {
    commentsRoot: retainedCount > 0 ? cmtsRoot : null,
    verifiedDeletedCount,
    retainedCount,
    retainedRows1Based: [...retainedRowsSet].sort((a, b) => a - b),
    updatedPriorPairs: updatedPairs,
    nextCid,
  };
}

export async function packageCleanedDocxBytes(
  srcEntries: Map<string, Uint8Array>,
  docRoot: XmlElement,
  commentsRoot: XmlElement | null,
): Promise<Uint8Array> {
  const outEntries = new Map<string, Uint8Array>();
  const hasComments = Boolean(
    commentsRoot && childElements(commentsRoot, "comment").length > 0,
  );

  for (const [name, data] of srcEntries.entries()) {
    const low = name.toLowerCase();
    if (
      low === "word/people.xml" ||
      low.includes("word/commentsextended") ||
      low.includes("word/commentsids") ||
      low.includes("word/commentsextensible")
    ) {
      continue;
    }
    if (low === "word/comments.xml") {
      continue;
    }
    if (low === "word/settings.xml") {
      outEntries.set(name, disableTrackRevisionsInSettingsBytes(data));
      continue;
    }
    outEntries.set(name, data);
  }

  if (hasComments && commentsRoot) {
    outEntries.set("word/comments.xml", serializeOoxmlBytes(commentsRoot));
  }

  const existingNamesLower = new Set(
    [...outEntries.keys(), "word/document.xml"].map((k) => k.toLowerCase()),
  );

  const patchedRels = patchDocumentRelsBytes(
    outEntries.get("word/_rels/document.xml.rels"),
    {
      hasComments,
      existingEntryNamesLower: existingNamesLower,
    },
  );
  outEntries.set("word/_rels/document.xml.rels", patchedRels.bytes);
  existingNamesLower.add("word/_rels/document.xml.rels");

  const docClone = cloneXmlElement(docRoot);
  sanitizeDocumentOoxmlTree(docClone, patchedRels.validHyperlinkRids);
  outEntries.set("word/document.xml", serializeOoxmlBytes(docClone));

  const patchedCt = patchContentTypesBytes(outEntries.get("[Content_Types].xml"), {
    hasComments,
    existingEntryNamesLower: existingNamesLower,
  });
  outEntries.set("[Content_Types].xml", patchedCt);

  return packZipEntries(outEntries, true);
}

// ---------------- 8. Monolingual Target-Language DOCX Export (Portrait A4) ----------------

export async function exportMonolingualCol3DocxBytes(
  srcEntries: Map<string, Uint8Array>,
  cleanedTrilingualRoot: XmlElement,
  langCode: string,
): Promise<Uint8Array> {
  const monoRoot = cloneXmlElement(cleanedTrilingualRoot);
  stripCommentMarkersFromTree(monoRoot);

  const body = findFirstChild(monoRoot, "body");
  if (!body) {
    throw new Error("导出外文单语稿失败：缺少 w:body");
  }
  const tbl = findFirstChild(body, "tbl");
  const isRtl = RTL_LANG_CODES.has((langCode || "").toUpperCase());

  const newParas: XmlElement[] = [];
  if (tbl) {
    for (const tr of childElements(tbl, "tr")) {
      const tcs = childElements(tr, "tc");
      if (tcs.length < 3) continue;
      if (isAllEmptyRow(tr)) {
        // Keep single blank spacer paragraph between sections
        if (
          newParas.length > 0 &&
          getParagraphPlainText(newParas[newParas.length - 1]).trim().length > 0
        ) {
          newParas.push(el("w:p"));
        }
        continue;
      }
      for (const p of childElements(tcs[2], "p")) {
        if (!getParagraphPlainText(p).trim()) continue;
        const pCopy = cloneXmlElement(p);
        if (isRtl) {
          let pPr = findFirstChild(pCopy, "pPr");
          if (!pPr) {
            pPr = el("w:pPr");
            pCopy.children.unshift(pPr);
          }
          upsertOrderedChild(pPr, "w:bidi", PPR_TAG_ORDER);
          sortElementChildrenByOrder(pPr, PPR_TAG_ORDER);
        }
        newParas.push(pCopy);
      }
    }
  }

  // Portrait A4 (11906 x 16838) with standard 1-inch (1440 dxa) margins
  const sectPr = findFirstChild(body, "sectPr") ?? el("w:sectPr");
  const pgSz = upsertOrderedChild(sectPr, "w:pgSz", SECTPR_TAG_ORDER);
  pgSz.attrs = [
    ["w:w", "11906"],
    ["w:h", "16838"],
  ];
  const pgMar = upsertOrderedChild(sectPr, "w:pgMar", SECTPR_TAG_ORDER);
  pgMar.attrs = [
    ["w:top", "1440"],
    ["w:right", "1440"],
    ["w:bottom", "1440"],
    ["w:left", "1440"],
    ["w:header", "851"],
    ["w:footer", "992"],
    ["w:gutter", "0"],
  ];
  sortElementChildrenByOrder(sectPr, SECTPR_TAG_ORDER);

  body.children = [...newParas, sectPr];
  return packageCleanedDocxBytes(srcEntries, monoRoot, null);
}

// ---------------- 9. Multi-Folder Grouping & Full Batch Merge Pipeline ----------------

interface ProcessedPartDoc {
  input: PartInputDoc;
  srcEntries: Map<string, Uint8Array>;
  root: XmlElement;
  commentsRoot: XmlElement | null;
  baseTitle: string;
  partNum: number | null;
  titleP: XmlElement;
  tbl: XmlElement | undefined;
  wasInternallyMerged: boolean;
  docLangCode: string;
  docLangTypo: ResolvedPartMergeTypography;
  docTriPrefix: string;
}

export function groupPartDocsForMerge<
  T extends { fileName: string; parentDir: string; baseTitle?: string },
>(
  items: T[],
  opts: { preserveInputOrder?: boolean; forceMergeByFolder?: boolean } = {},
): T[][] {
  const groupsMap = new Map<string, T[]>();
  const groupOrder: string[] = [];
  const titleToKey = new Map<string, string>();

  for (const item of items) {
    const normParent = (item.parentDir || "").replace(/\\/g, "/").replace(/\/+$/, "").toLowerCase();
    const bt = (item.baseTitle || "").trim();
    let gKey: string;
    if (opts.forceMergeByFolder) {
      gKey = `${normParent}::__manual_folder_group__`;
    } else {
      gKey = extractArticleGroupKey(item.parentDir, item.fileName, bt);
      const btNorm = bt.replace(/[\s_\-—–《》“”"']+/g, "").toLowerCase();
      const titleLookup = `${normParent}::title::${btNorm}`;
      if (btNorm && titleToKey.has(titleLookup)) {
        gKey = titleToKey.get(titleLookup)!;
      } else if (btNorm) {
        titleToKey.set(titleLookup, gKey);
      }
    }
    if (!groupsMap.has(gKey)) {
      groupsMap.set(gKey, []);
      groupOrder.push(gKey);
    }
    groupsMap.get(gKey)!.push(item);
  }

  return groupOrder.map((gk) => {
    const grp = groupsMap.get(gk)!;
    if (opts.preserveInputOrder || opts.forceMergeByFolder) {
      return [...grp];
    }
    return naturalSortPartItems(grp, (x) => x.fileName);
  });
}

export function previewExpectedOutputNames(opts: {
  docs: Array<{
    id: string;
    fileName: string;
    parentDir: string;
    baseTitle: string;
    partNum: number | null;
    col3Sample?: string;
  }>;
  outputMode: PartOutputMode;
  preserveInputOrder?: boolean;
  forceMergeByFolder?: boolean;
  langCode: string;
  triPrefixOverride?: string;
  dateYmd: string;
  languages?: PartMergeLangEntry[];
}): Map<string, string> {
  const langs = opts.languages ?? DEFAULT_PART_MERGE_LANGUAGES;
  const dt = (opts.dateYmd || "").replace(/\D/g, "") || new Date().toISOString().slice(0, 10).replace(/-/g, "");
  const outMap = new Map<string, string>();

  const resolveDocPrefix = (doc: { fileName: string; parentDir: string; col3Sample?: string }) => {
    const ov = (opts.triPrefixOverride || "").trim().replace(/_+$/, "");
    if (ov) return ov;
    let code = (opts.langCode || "AUTO").trim().toUpperCase();
    if (code === "AUTO") {
      code =
        detectPartLangCodeFromHint(
          `${getParentFolderName(doc.parentDir)} ${doc.fileName}`,
          langs,
        ) ||
        detectLangCodeFromCol3Script(doc.col3Sample || "") ||
        "AUTO";
    }
    return getPartMergeTriPrefix(code, langs);
  };

  if (opts.outputMode === "single_only") {
    // Assign synthetic part numbers if unnumbered duplicates share exact baseTitle
    const counts = new Map<string, number>();
    for (const d of opts.docs) {
      if (d.partNum === null) {
        const k = d.baseTitle.trim().toLowerCase();
        counts.set(k, (counts.get(k) ?? 0) + 1);
      }
    }
    const seq = new Map<string, number>();
    for (const d of opts.docs) {
      let pn = d.partNum;
      if (pn === null) {
        const k = d.baseTitle.trim().toLowerCase();
        if ((counts.get(k) ?? 0) > 1) {
          pn = (seq.get(k) ?? 0) + 1;
          seq.set(k, pn);
        }
      }
      outMap.set(d.id, buildFellowshipOutputName(resolveDocPrefix(d), d.baseTitle, dt, pn));
    }
    return outMap;
  }

  const groups = groupPartDocsForMerge(opts.docs, {
    preserveInputOrder: opts.preserveInputOrder,
    forceMergeByFolder: opts.forceMergeByFolder,
  });
  for (const grp of groups) {
    if (grp.length === 0) continue;
    const first = grp[0];
    const pfx = resolveDocPrefix(first);
    const mergedName = buildFellowshipOutputName(pfx, first.baseTitle, dt, null);
    for (const d of grp) {
      if (opts.outputMode === "both") {
        const singleName = buildFellowshipOutputName(
          resolveDocPrefix(d),
          d.baseTitle,
          dt,
          d.partNum,
        );
        outMap.set(d.id, `${singleName}  +  ${mergedName}`);
      } else {
        outMap.set(d.id, mergedName);
      }
    }
  }
  return outMap;
}

export async function runPartMergePipeline(
  options: PartMergePipelineOptions,
): Promise<PartMergePipelineResult> {
  const log = (msg: string) => options.onLog?.(msg);
  const prog = (pct: number, stage: string) => options.onProgress?.(pct, stage);

  if (!options.docs || options.docs.length === 0) {
    throw new Error("未提供任何待整理的 .docx 文档");
  }

  const langs = options.languages ?? DEFAULT_PART_MERGE_LANGUAGES;
  const outputMode: PartOutputMode = options.outputMode || "merged_only";
  const quoteMode: PartQuoteMode = options.quoteMode || "auto";
  const dtStr =
    (options.dateYmd || "").replace(/\D/g, "") ||
    new Date().toISOString().slice(0, 10).replace(/-/g, "");

  const sortedDocs = options.preserveInputOrder
    ? [...options.docs]
    : naturalSortPartItems(options.docs, (d) => d.fileName);

  // Resolve batch-level fallback language
  let resolvedCode = (options.langCode || "AUTO").trim().toUpperCase();
  if (resolvedCode === "AUTO") {
    const hintBlob = [
      getParentFolderName(sortedDocs[0].parentDir),
      ...sortedDocs.slice(0, 3).map((d) => d.fileName),
    ].join(" ");
    const det = detectPartLangCodeFromHint(hintBlob, langs);
    if (det) resolvedCode = det;
  }

  // Warn about missing Part numbers within any section group
  const secPartGroups = new Map<string, number[]>();
  for (const d of sortedDocs) {
    const { section, partNum } = splitStemSectionAndPart(d.fileName);
    if (partNum !== null) {
      const k = section.toLowerCase();
      const arr = secPartGroups.get(k) ?? [];
      arr.push(partNum);
      secPartGroups.set(k, arr);
    }
  }
  for (const [secK, pnums] of secPartGroups.entries()) {
    if (pnums.length >= 2) {
      const minP = Math.min(...pnums);
      const maxP = Math.max(...pnums);
      const present = new Set(pnums);
      const missing: number[] = [];
      for (let n = minP; n <= maxP; n += 1) {
        if (!present.has(n)) missing.push(n);
      }
      if (missing.length > 0) {
        log(
          `⚠️ 提醒：分篇组「${secK.slice(0, 40)}」检测到序号跳号，缺失 Part [${missing.join(", ")}]，请留意是否漏拖文件！`,
        );
      }
    }
  }

  const processedDocs: ProcessedPartDoc[] = [];
  const aiFailedItems: string[] = [];
  const retainedCommentsSummary: string[] = [];
  let priorParaPairs: Array<{ enNorm: string; tgNorm: string }> = [];
  let globalNextCid = 1;
  const totalFiles = sortedDocs.length;

  for (let idx = 0; idx < totalFiles; idx += 1) {
    const docItem = sortedDocs[idx];
    const basePct = 5 + (idx / Math.max(1, totalFiles)) * 75;
    prog(basePct, `正在清洗并还原格式 [${idx + 1}/${totalFiles}]：${docItem.fileName}`);
    log(`▶ [${idx + 1}/${totalFiles}] 处理文档：${docItem.fileName}`);

    const rawBytes = await docItem.getBytes();
    const srcEntries = await unzipEntries(rawBytes);
    const docXmlBytes = srcEntries.get("word/document.xml");
    if (!docXmlBytes) {
      throw new Error(`无效的 .docx 文档（缺少 word/document.xml）：${docItem.fileName}`);
    }
    const docRoot = parseSafeOoxml(docXmlBytes);
    const rawCommentsDict = loadCommentsDict(srcEntries);

    const sdtCount = unwrapAllSdts(docRoot);
    const revCount = acceptRevisionsAndStripHighlights(docRoot, false);
    const nbspCount = normalizeNonbreakingSpacesInTree(docRoot);

    for (const preTbl of findAllDescendants(docRoot, "tbl")) {
      stripStaggeredGridPropsFromTable(preTbl);
    }

    const internalMerge = mergeInternalPartTablesInBody(docRoot, outputMode);
    enforceLandscapePageSetup(docRoot);
    const { baseTitle, partNum, titleP } = cleanBodyHeaderAndExtractTitle(
      docRoot,
      docItem.fileName,
      internalMerge.merged && totalFiles === 1,
    );

    const body = findFirstChild(docRoot, "body")!;
    const tbl = findFirstChild(body, "tbl");

    // Resolve per-document language
    let docLangCode = (options.langCode || "AUTO").trim().toUpperCase();
    if (docLangCode === "AUTO") {
      const detHint = detectPartLangCodeFromHint(
        `${getParentFolderName(docItem.parentDir)} ${docItem.fileName}`,
        langs,
      );
      if (detHint) {
        docLangCode = detHint;
      } else if (tbl) {
        let c3Sample = "";
        for (const tr of childElements(tbl, "tr").slice(0, 6)) {
          const tcs = childElements(tr, "tc");
          if (tcs.length >= 3) c3Sample += `${getCellPlainText(tcs[2]).slice(0, 400)}\n`;
        }
        const detScript = detectLangCodeFromCol3Script(c3Sample);
        if (detScript) docLangCode = detScript;
      }
    }
    if (docLangCode === "AUTO") {
      docLangCode = resolvedCode;
    }
    if (resolvedCode === "AUTO" && docLangCode !== "AUTO") {
      resolvedCode = docLangCode;
    }

    const docLangTypo = getPartMergeLangTypography(docLangCode, langs);
    const docTriPrefix =
      (options.triPrefixOverride || "").trim().replace(/_+$/, "") ||
      getPartMergeTriPrefix(docLangCode, langs);
    const isThaiDoc = docLangCode === "TH";

    cleanTableTrailingSpacesAndEmptyParagraphs(tbl, isThaiDoc);

    const extractedCmts = extractTableCommentRecords(tbl, rawCommentsDict);
    stripCommentMarkersFromTree(docRoot);

    const citHintsMap = captureTableCitationHints(tbl);

    const applyQCol2 = quoteMode !== "skip";
    let applyQCol3 =
      quoteMode === "skip" ? false : quoteMode === "curly" ? true : docLangCode !== "FR";
    if (quoteMode === "auto" && applyQCol3 && tbl) {
      let sampleC3 = "";
      for (const tr of childElements(tbl, "tr").slice(0, 5)) {
        const tcs = childElements(tr, "tc");
        if (tcs.length >= 3) sampleC3 += getCellPlainText(tcs[2]).slice(0, 300);
      }
      if (sampleC3.includes("«") && sampleC3.includes("»")) {
        applyQCol3 = false;
      }
    }

    applyCurlyQuotesToTable(tbl, applyQCol2, applyQCol3);

    const syncStats = await syncTableCol3BlueRedBold({
      tbl,
      langCode: docLangCode,
      enableAiCol3: Boolean(options.enableAiCol3),
      syncRed: options.syncRed !== false,
      aiAlignSpans: options.aiAlignSpans,
      onLog: log,
    });
    if (syncStats.failedRows.length > 0) {
      aiFailedItems.push(`${docItem.fileName}（第 [${syncStats.failedRows.join(", ")}] 行）`);
    }

    const citCnt = enforceTableSpacingAndTypography({
      tbl,
      langCode: docLangCode,
      langTypo: docLangTypo,
      citationHintsMap: citHintsMap,
    });

    let retainedCmtsRoot: XmlElement | null = null;
    let verifiedDelCnt = extractedCmts.length;
    let retainedCmtCnt = 0;

    if (!options.deleteComments && extractedCmts.length > 0) {
      const cmtRes = verifyAndRetainFellowshipComments({
        tbl,
        commentRecords: extractedCmts,
        priorDocParaPairs: priorParaPairs,
        nextCidStart: globalNextCid,
      });
      retainedCmtsRoot = cmtRes.commentsRoot;
      verifiedDelCnt = cmtRes.verifiedDeletedCount;
      retainedCmtCnt = cmtRes.retainedCount;
      priorParaPairs = cmtRes.updatedPriorPairs;
      globalNextCid = cmtRes.nextCid;
      if (cmtRes.retainedRows1Based.length > 0) {
        retainedCommentsSummary.push(
          `${docItem.fileName}（保留 ${retainedCmtCnt} 条不一致/提示批注，位于第 [${cmtRes.retainedRows1Based.join(", ")}] 行）`,
        );
      }
    }

    cleanTableTrailingSpacesAndEmptyParagraphs(tbl, isThaiDoc);
    const widths = balanceThreeColumnWidths(docRoot, tbl, docLangTypo);

    const mergeNote = internalMerge.merged
      ? ` | 文档内合并 ${internalMerge.extraTablesCount + 1} 个part表`
      : "";
    const fontNote = docLangTypo.font ? ` | 外文字体 ${docLangTypo.font}` : "";
    const cmtNote =
      extractedCmts.length > 0
        ? options.deleteComments
          ? `已强制删除批注 ${verifiedDelCnt} 条`
          : `核对批注(一致已删 ${verifiedDelCnt} 条, 留审 ${retainedCmtCnt} 条)`
        : `清修订 ${revCount} 处`;
    const nbspNote = nbspCount > 0 ? ` | 净化不间断空格 ${nbspCount} 处` : "";

    log(
      `   ✓ 拆控件 ${sdtCount} 处 | ${cmtNote}${nbspNote}${mergeNote} | ` +
        `第3列样式同步(确定性 ${syncStats.tier1Synced} 处, AI/本地 ${syncStats.aiSynced + syncStats.localFallbackSynced} 段) | ` +
        `摘自字号 ${citCnt} 处${fontNote} | 列宽 (${widths.join(", ")})`,
    );

    processedDocs.push({
      input: docItem,
      srcEntries,
      root: docRoot,
      commentsRoot: retainedCmtsRoot,
      baseTitle,
      partNum,
      titleP,
      tbl,
      wasInternallyMerged: internalMerge.merged,
      docLangCode,
      docLangTypo,
      docTriPrefix,
    });
  }

  // Assign synthetic sequential part numbers ONLY when multiple unnumbered files share the exact same baseTitle
  const titleNoneCounts = new Map<string, number>();
  for (const item of processedDocs) {
    if (item.partNum === null) {
      const k = item.baseTitle.trim().toLowerCase();
      titleNoneCounts.set(k, (titleNoneCounts.get(k) ?? 0) + 1);
    }
  }
  const titleSeqTracker = new Map<string, number>();
  for (const item of processedDocs) {
    if (item.partNum === null) {
      const k = item.baseTitle.trim().toLowerCase();
      if ((titleNoneCounts.get(k) ?? 0) > 1) {
        const seqN = (titleSeqTracker.get(k) ?? 0) + 1;
        titleSeqTracker.set(k, seqN);
        item.partNum = seqN;
      }
    }
  }

  const generatedFiles: PartMergeGeneratedFile[] = [];
  const usedRelativePaths = new Set<string>();
  const ensureUniqueRelName = (fname: string): string => {
    let candidate = fname;
    let counter = 2;
    while (usedRelativePaths.has(candidate.toLowerCase())) {
      const stem = getFileStem(fname);
      candidate = `${stem}_${counter}.docx`;
      counter += 1;
    }
    usedRelativePaths.add(candidate.toLowerCase());
    return candidate;
  };

  if (outputMode === "single_only" || outputMode === "both") {
    prog(84, "正在导出单篇整理定稿（修订模式：关闭）...");
    for (const item of processedDocs) {
      if (outputMode === "both" && totalFiles === 1 && item.partNum === null) {
        continue;
      }
      const outName = ensureUniqueRelName(
        buildFellowshipOutputName(
          item.docTriPrefix,
          item.baseTitle,
          dtStr,
          item.partNum,
        ),
      );
      if (item.partNum !== null) {
        setCleanTopTitleParagraph(
          item.titleP,
          `${item.baseTitle}-${String(item.partNum).padStart(2, "0")}`,
        );
      } else {
        setCleanTopTitleParagraph(item.titleP, item.baseTitle);
      }
      const outBytes = await packageCleanedDocxBytes(
        item.srcEntries,
        item.root,
        item.commentsRoot,
      );
      const rowCount = item.tbl ? childElements(item.tbl, "tr").length : 0;
      generatedFiles.push({
        relativePath: outName,
        fileName: outName,
        bytes: outBytes,
        kind: "single_trilingual",
        groupTitle: item.baseTitle,
        rowCount,
      });
      log(`✅ 已生成单篇整理稿：${outName}`);

      if (options.exportMonolingual && outputMode === "single_only") {
        const monoName = ensureUniqueRelName(
          buildMonolingualOutputName(
            item.docLangCode,
            item.baseTitle,
            dtStr,
            item.partNum,
          ),
        );
        const monoBytes = await exportMonolingualCol3DocxBytes(
          item.srcEntries,
          item.root,
          item.docLangCode,
        );
        generatedFiles.push({
          relativePath: monoName,
          fileName: monoName,
          bytes: monoBytes,
          kind: "monolingual",
          groupTitle: item.baseTitle,
          rowCount,
        });
        log(`📄 已生成外文单语稿：${monoName}`);
      }
    }
  }

  if (outputMode === "merged_only" || outputMode === "both") {
    const wrappedForGroup = processedDocs.map((p) => ({
      fileName: p.input.fileName,
      parentDir: p.input.parentDir,
      baseTitle: p.baseTitle,
      doc: p,
    }));
    const articleGroups = groupPartDocsForMerge(wrappedForGroup, {
      preserveInputOrder: options.preserveInputOrder,
      forceMergeByFolder: options.forceMergeByFolder,
    });

    prog(
      92,
      `正在按顺序合并 ${articleGroups.length} 篇总文档并全局均衡三列宽度...`,
    );

    for (let gIdx = 0; gIdx < articleGroups.length; gIdx += 1) {
      const grpDocs = articleGroups[gIdx].map((w) => w.doc);
      const first = grpDocs[0];
      const mergedRoot = cloneXmlElement(first.root);
      let mergedCommentsRoot: XmlElement | null = options.deleteComments
        ? null
        : newCommentsRoot();

      if (mergedCommentsRoot && first.commentsRoot) {
        for (const cEl of childElements(first.commentsRoot, "comment")) {
          mergedCommentsRoot.children.push(cloneXmlElement(cEl));
        }
      }

      enforceLandscapePageSetup(mergedRoot);
      const mergedBody = findFirstChild(mergedRoot, "body")!;
      const mergedTitleP = findFirstChild(mergedBody, "p");
      const mergedTbl = findFirstChild(mergedBody, "tbl");

      if (mergedTitleP) {
        setCleanTopTitleParagraph(mergedTitleP, first.baseTitle);
      }

      if (mergedTbl) {
        const p1Rows = childElements(mergedTbl, "tr");
        const seenHeaders = p1Rows.slice(0, Math.min(2, p1Rows.length));

        for (const extra of grpDocs.slice(1)) {
          if (!extra.tbl) continue;
          const extraRows = childElements(extra.tbl, "tr");
          appendPartRowsIntoTable(mergedTbl, extra.tbl, seenHeaders, true);
          if (extraRows.length > 0) {
            seenHeaders.push(...extraRows.slice(0, Math.min(2, extraRows.length)));
          }
          if (mergedCommentsRoot && extra.commentsRoot) {
            for (const cEl of childElements(extra.commentsRoot, "comment")) {
              mergedCommentsRoot.children.push(cloneXmlElement(cEl));
            }
          }
        }
      }

      if (
        mergedCommentsRoot &&
        childElements(mergedCommentsRoot, "comment").length === 0
      ) {
        mergedCommentsRoot = null;
      }

      cleanTableTrailingSpacesAndEmptyParagraphs(
        mergedTbl,
        first.docLangCode === "TH",
      );
      const mergedWidths = balanceThreeColumnWidths(
        mergedRoot,
        mergedTbl,
        first.docLangTypo,
      );
      const totalMergedRows = mergedTbl ? childElements(mergedTbl, "tr").length : 0;

      const mergedName = ensureUniqueRelName(
        buildFellowshipOutputName(first.docTriPrefix, first.baseTitle, dtStr, null),
      );
      const mergedBytes = await packageCleanedDocxBytes(
        first.srcEntries,
        mergedRoot,
        mergedCommentsRoot,
      );
      generatedFiles.push({
        relativePath: mergedName,
        fileName: mergedName,
        bytes: mergedBytes,
        kind: "merged_trilingual",
        groupTitle: first.baseTitle,
        rowCount: totalMergedRows,
      });
      log(
        `🎉 [${gIdx + 1}/${articleGroups.length}] 已生成汇总合并总文档（由 ${grpDocs.length} 个分篇合并，共 ${totalMergedRows} 行 | 列宽 (${mergedWidths.join(", ")})）：${mergedName}`,
      );

      if (options.exportMonolingual) {
        const monoName = ensureUniqueRelName(
          buildMonolingualOutputName(
            first.docLangCode,
            first.baseTitle,
            dtStr,
            null,
          ),
        );
        const monoBytes = await exportMonolingualCol3DocxBytes(
          first.srcEntries,
          mergedRoot,
          first.docLangCode,
        );
        generatedFiles.push({
          relativePath: monoName,
          fileName: monoName,
          bytes: monoBytes,
          kind: "monolingual",
          groupTitle: first.baseTitle,
          rowCount: totalMergedRows,
        });
        log(
          `📄 [${gIdx + 1}/${articleGroups.length}] 已生成外文单语稿：${monoName}`,
        );
      }
    }
  }

  const finalTypo = getPartMergeLangTypography(resolvedCode, langs);
  const finalPrefix =
    (options.triPrefixOverride || "").trim().replace(/_+$/, "") ||
    getPartMergeTriPrefix(resolvedCode, langs);

  prog(100, `整理完成！共输出 ${generatedFiles.length} 份文档`);
  return {
    files: generatedFiles,
    langCode: resolvedCode,
    triPrefix: finalPrefix,
    font: finalTypo.font,
    aiFailedItems,
    retainedComments: retainedCommentsSummary,
  };
}

// ---------------- 10. Sub-Tab 6B: Batch Split Whole Articles by Reference Parts (拆part) ----------------

interface SplitMatchUnit {
  idx: number;
  cn: string;
  en: string;
  cnNorm: string;
  enNorm: string;
  isEmpty: boolean;
  isShortHeader: boolean;
}

interface DocxMatchInfo {
  doc: PartInputDoc;
  hasTable: boolean;
  units: SplitMatchUnit[];
  cnGrams: Set<string>;
  enGrams: Set<string>;
}

function normSplitMatchCn(s: string): string {
  return (s || "").replace(/[\s\u3000\p{P}\p{S}_]+/gu, "").toLowerCase();
}

function normSplitMatchEn(s: string): string {
  const clean = (s || "").replace(/\(\s*(?:s|pl)\s*\)/gi, "");
  const words = clean.toLowerCase().match(/[a-z0-9]+/g) ?? [];
  return words.join(" ");
}

function diceBigramsSimilarity(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) return 0;
  const mapA = new Map<string, number>();
  for (let i = 0; i < a.length - 1; i += 1) {
    const bg = a.slice(i, i + 2);
    mapA.set(bg, (mapA.get(bg) ?? 0) + 1);
  }
  let matches = 0;
  for (let i = 0; i < b.length - 1; i += 1) {
    const bg = b.slice(i, i + 2);
    const cnt = mapA.get(bg) ?? 0;
    if (cnt > 0) {
      matches += 1;
      mapA.set(bg, cnt - 1);
    }
  }
  return (2 * matches) / (a.length - 1 + (b.length - 1));
}

async function extractDocxMatchUnits(doc: PartInputDoc): Promise<DocxMatchInfo> {
  const bytes = await doc.getBytes();
  const entries = await unzipEntries(bytes);
  const docBytes = entries.get("word/document.xml");
  if (!docBytes) {
    throw new Error(`无效的 .docx 文档（缺少 word/document.xml）：${doc.fileName}`);
  }
  const root = parseSafeOoxml(docBytes);
  unwrapAllSdts(root);
  acceptRevisionsAndStripHighlights(root, false);

  const body = findFirstChild(root, "body");
  const tbl = body ? findFirstChild(body, "tbl") : undefined;
  const units: SplitMatchUnit[] = [];
  const cnGrams = new Set<string>();
  const enGrams = new Set<string>();

  const addGrams = (cnT: string, enT: string) => {
    const nc = normSplitMatchCn(cnT);
    if (nc.length >= 10) {
      const step = Math.max(4, Math.floor(nc.length / 25));
      for (let k = 0; k <= nc.length - 10; k += step) {
        cnGrams.add(nc.slice(k, k + 10));
      }
    }
    const ne = normSplitMatchEn(enT);
    const ew = ne ? ne.split(" ") : [];
    if (ew.length >= 5) {
      const stepE = Math.max(2, Math.floor(ew.length / 25));
      for (let k = 0; k <= ew.length - 5; k += stepE) {
        enGrams.add(ew.slice(k, k + 5).join(" "));
      }
    }
  };

  if (tbl) {
    childElements(tbl, "tr").forEach((tr, rIdx) => {
      const tcs = childElements(tr, "tc");
      const c1 = tcs[0] ? getCellPlainText(tcs[0]).trim() : "";
      const c2 = tcs[1] ? getCellPlainText(tcs[1]).trim() : "";
      const c3 = tcs[2] ? getCellPlainText(tcs[2]).trim() : "";
      const hasCjk = /[\u4e00-\u9fff]/.test(c1);
      const cnVal = hasCjk ? c1 : "";
      const enVal = hasCjk ? c2 : /[A-Za-z]{3,}/.test(c1) ? c1 : c2;
      const isEmpty = !(c1 || c2 || c3);
      units.push({
        idx: rIdx,
        cn: cnVal,
        en: enVal,
        cnNorm: normSplitMatchCn(cnVal),
        enNorm: normSplitMatchEn(enVal),
        isEmpty,
        isShortHeader: !isEmpty && (cnVal || enVal).length <= 65 && rIdx <= 2,
      });
      addGrams(cnVal, enVal);
    });
  } else if (body) {
    let pIdx = 0;
    for (const pEl of childElements(body, "p")) {
      const tx = getParagraphPlainText(pEl).trim();
      if (isBoilerplateHeaderParagraph(tx)) continue;
      const hasCjk = /[\u4e00-\u9fff]/.test(tx);
      const cnVal = hasCjk ? tx : "";
      const enVal = hasCjk ? "" : tx;
      units.push({
        idx: pIdx,
        cn: cnVal,
        en: enVal,
        cnNorm: normSplitMatchCn(cnVal),
        enNorm: normSplitMatchEn(enVal),
        isEmpty: !tx,
        isShortHeader: Boolean(tx) && tx.length <= 65 && pIdx <= 2,
      });
      addGrams(cnVal, enVal);
      pIdx += 1;
    }
  }

  return {
    doc,
    hasTable: Boolean(tbl),
    units,
    cnGrams,
    enGrams,
  };
}

function unitSimilarity(uWhole: SplitMatchUnit, uRef: SplitMatchUnit): number {
  let best = 0;
  const wc = uWhole.cnNorm;
  const rc = uRef.cnNorm;
  if (wc && rc) {
    if (wc === rc) return 1;
    if (rc.length >= 10 && (wc.includes(rc) || rc.includes(wc))) {
      best = Math.max(best, 0.93);
    } else {
      best = Math.max(best, diceBigramsSimilarity(wc.slice(0, 260), rc.slice(0, 260)));
    }
  }
  const we = uWhole.enNorm;
  const reS = uRef.enNorm;
  if (we && reS) {
    if (we === reS) return 1;
    if (reS.length >= 20 && (we.includes(reS) || reS.includes(we))) {
      best = Math.max(best, 0.93);
    } else {
      best = Math.max(best, diceBigramsSimilarity(we.slice(0, 350), reS.slice(0, 350)));
    }
  }
  return best;
}

function findPartStartIndexInWhole(
  wholeUnits: SplitMatchUnit[],
  refUnits: SplitMatchUnit[],
  minIdx: number,
  maxIdx: number,
  wholeHeaderNorms: Set<string>,
): number {
  const anchors: SplitMatchUnit[] = [];
  for (const ru of refUnits) {
    if (ru.isEmpty) continue;
    const keyR = ru.cnNorm || ru.enNorm;
    if (!keyR) continue;
    if (ru.isShortHeader && wholeHeaderNorms.has(keyR)) continue;
    anchors.push(ru);
    if (anchors.length >= 3) break;
  }
  if (anchors.length === 0) return minIdx;

  const firstAnc = anchors[0];
  let bestI = minIdx;
  let bestSc = -1;
  const endBound = Math.max(minIdx + 1, maxIdx);

  for (let i = minIdx; i < endBound; i += 1) {
    const wu = wholeUnits[i];
    if (!wu || wu.isEmpty) continue;
    let sc = unitSimilarity(wu, firstAnc);
    if (sc >= 0.45 && anchors.length >= 2) {
      const nxt = wholeUnits.slice(i + 1, Math.min(wholeUnits.length, i + 4)).find((u) => !u.isEmpty);
      if (nxt) {
        sc += 0.25 * unitSimilarity(nxt, anchors[1]);
      }
    }
    if (sc > bestSc) {
      bestSc = sc;
      bestI = i;
    }
  }
  return bestI;
}

export async function splitWholeArticlesByReferenceParts(
  options: SplitByReferenceOptions,
): Promise<SplitByReferenceResult> {
  const log = (msg: string) => options.onLog?.(msg);
  const prog = (pct: number, stage: string) => options.onProgress?.(pct, stage);

  if (!options.wholeDocs || options.wholeDocs.length === 0) {
    throw new Error("未提供任何待拆分的整篇 .docx 文档");
  }
  if (!options.referenceDocs || options.referenceDocs.length === 0) {
    throw new Error("在旧分part参考路径中未找到任何 .docx 分part文档");
  }

  const dtStr =
    (options.dateYmd || "").replace(/\D/g, "") ||
    new Date().toISOString().slice(0, 10).replace(/-/g, "");

  prog(5, "正在扫描并解析旧分part参考目录...");

  // Group reference part files by article group key
  const groupedRefs = new Map<string, PartInputDoc[]>();
  const refOrder: string[] = [];
  for (const rf of options.referenceDocs) {
    const gk = extractArticleGroupKey(rf.parentDir, rf.fileName);
    if (!groupedRefs.has(gk)) {
      groupedRefs.set(gk, []);
      refOrder.push(gk);
    }
    groupedRefs.get(gk)!.push(rf);
  }

  interface RefGroupBundle {
    groupKey: string;
    artKey: string;
    label: string;
    partInfos: DocxMatchInfo[];
    cnGrams: Set<string>;
    enGrams: Set<string>;
  }

  const refGroups: RefGroupBundle[] = [];
  for (const gk of refOrder) {
    const partsSorted = naturalSortPartItems(groupedRefs.get(gk)!, (x) => x.fileName);
    const partInfos: DocxMatchInfo[] = [];
    const cnAll = new Set<string>();
    const enAll = new Set<string>();
    for (const pf of partsSorted) {
      const pi = await extractDocxMatchUnits(pf);
      partInfos.push(pi);
      for (const g of pi.cnGrams) cnAll.add(g);
      for (const g of pi.enGrams) enAll.add(g);
    }
    const artKey = gk.split("::")[1] ?? gk;
    const folderLabel = getParentFolderName(partsSorted[0].parentDir) || artKey;
    refGroups.push({
      groupKey: gk,
      artKey,
      label: folderLabel,
      partInfos,
      cnGrams: cnAll,
      enGrams: enAll,
    });
  }

  log(
    `📂 已加载待拆分整篇：${options.wholeDocs.length} 篇 ｜ 参考分part组：${refGroups.length} 组`,
  );

  const generatedFiles: PartMergeGeneratedFile[] = [];
  const articleFolders: string[] = [];
  const unmatchedArticles: string[] = [];
  const usedRefIdxs = new Set<number>();

  for (let wIdx = 0; wIdx < options.wholeDocs.length; wIdx += 1) {
    const wf = options.wholeDocs[wIdx];
    const pctB = 10 + (wIdx / Math.max(1, options.wholeDocs.length)) * 85;
    prog(pctB, `正在匹配并拆分 [${wIdx + 1}/${options.wholeDocs.length}]：${wf.fileName}`);

    const wInfo = await extractDocxMatchUnits(wf);
    const wUnits = wInfo.units;
    if (wUnits.length === 0) {
      unmatchedArticles.push(`${wf.fileName}（文档无有效内容）`);
      log(`⚠️ 跳过空文档：${wf.fileName}`);
      continue;
    }

    const wArtKey = extractArticleGroupKey(wf.parentDir, wf.fileName).split("::")[1] ?? "";
    let bestGIdx = -1;
    let bestScore = 0;

    refGroups.forEach((rg, gI) => {
      let cnInter = 0;
      if (wInfo.cnGrams.size > 0 && rg.cnGrams.size > 0) {
        for (const g of wInfo.cnGrams) {
          if (rg.cnGrams.has(g)) cnInter += 1;
        }
      }
      const cnOv =
        wInfo.cnGrams.size > 0 && rg.cnGrams.size > 0
          ? cnInter / Math.max(1, Math.min(wInfo.cnGrams.size, rg.cnGrams.size))
          : 0;

      let enInter = 0;
      if (wInfo.enGrams.size > 0 && rg.enGrams.size > 0) {
        for (const g of wInfo.enGrams) {
          if (rg.enGrams.has(g)) enInter += 1;
        }
      }
      const enOv =
        wInfo.enGrams.size > 0 && rg.enGrams.size > 0
          ? enInter / Math.max(1, Math.min(wInfo.enGrams.size, rg.enGrams.size))
          : 0;

      const contentSc = Math.max(cnOv, enOv);
      const titleSc = diceBigramsSimilarity(wArtKey, rg.artKey);
      let sc = contentSc * 0.8 + titleSc * 0.2;
      if (usedRefIdxs.has(gI) && options.wholeDocs.length <= refGroups.length) {
        sc -= 0.05;
      }
      if (sc > bestScore) {
        bestScore = sc;
        bestGIdx = gI;
      }
    });

    if (
      bestGIdx < 0 ||
      (bestScore < 0.18 && !(options.wholeDocs.length === 1 && refGroups.length === 1))
    ) {
      unmatchedArticles.push(wf.fileName);
      log(
        `⚠️ 未在参考目录中找到与《${wf.fileName}》匹配的分part参考稿（最高匹配度 ${bestScore.toFixed(2)}），已跳过。`,
      );
      continue;
    }

    usedRefIdxs.add(bestGIdx);
    const rg = refGroups[bestGIdx];
    const kParts = rg.partInfos.length;
    log(
      `\n✂️ [${wIdx + 1}/${options.wholeDocs.length}] 拆分《${wf.fileName}》 ↔ 参考组「${rg.label}」（共 ${kParts} 个 Part）`,
    );

    const wholeHdrNorms = new Set<string>();
    for (const u of wUnits.slice(0, 2)) {
      const k = u.cnNorm || u.enNorm;
      if (!u.isEmpty && k) wholeHdrNorms.add(k);
    }

    const totalU = wUnits.length;
    const splitStarts: number[] = [0];
    let curMin = 1;
    for (let pK = 1; pK < kParts; pK += 1) {
      const remParts = kParts - pK;
      const maxAllowed = Math.max(curMin + 1, totalU - remParts + 1);
      const sIdx = findPartStartIndexInWhole(
        wUnits,
        rg.partInfos[pK].units,
        Math.min(curMin, Math.max(0, totalU - 1)),
        Math.min(totalU, maxAllowed),
        wholeHdrNorms,
      );
      splitStarts.push(sIdx);
      curMin = Math.min(Math.max(0, totalU - 1), sIdx + 1);
    }
    splitStarts.push(totalU);

    const rawStem = getFileStem(wf.fileName);
    let cleanStem = rawStem.replace(/[\s_\-—–]*20\d{6}\s*$/, "").trim();
    cleanStem = cleanStem.replace(/[\s_\-—–]*三语稿\s*$/, "").trim() || rawStem;
    const subFolderName = sanitizePartFilenameSegment(cleanStem, "拆分分篇");
    articleFolders.push(subFolderName);

    const wfBytes = await wf.getBytes();
    const wfEntries = await unzipEntries(wfBytes);
    const origRoot = parseSafeOoxml(wfEntries.get("word/document.xml")!);
    unwrapAllSdts(origRoot);
    acceptRevisionsAndStripHighlights(origRoot, false);
    const origCmts = loadCommentsDict(wfEntries);

    for (let pIdx = 0; pIdx < kParts; pIdx += 1) {
      const uS = splitStarts[pIdx];
      const uE = splitStarts[pIdx + 1];
      const partRoot = cloneXmlElement(origRoot);
      const pBody = findFirstChild(partRoot, "body");
      const pTbl = pBody ? findFirstChild(pBody, "tbl") : undefined;
      let partRowCount = Math.max(0, uE - uS);

      if (pTbl) {
        const allTrs = childElements(pTbl, "tr");
        const keepTrs = new Set(allTrs.slice(uS, Math.min(allTrs.length, uE)));
        pTbl.children = pTbl.children.filter(
          (c) => !(c.kind === "element" && localTag(c.tag) === "tr" && !keepTrs.has(c)),
        );
        const remTrs = childElements(pTbl, "tr");
        while (pIdx > 0 && remTrs.length > 1 && isAllEmptyRow(remTrs[0])) {
          const drop = remTrs.shift()!;
          pTbl.children = pTbl.children.filter((c) => c !== drop);
        }
        while (remTrs.length > 1 && isAllEmptyRow(remTrs[remTrs.length - 1])) {
          const drop = remTrs.pop()!;
          pTbl.children = pTbl.children.filter((c) => c !== drop);
        }
        partRowCount = remTrs.length;
      } else if (pBody) {
        const nonBpPs = childElements(pBody, "p").filter(
          (pEl) => !isBoilerplateHeaderParagraph(getParagraphPlainText(pEl).trim()),
        );
        const keepPs = new Set(nonBpPs.slice(uS, uE));
        pBody.children = pBody.children.filter(
          (c) => !(c.kind === "element" && localTag(c.tag) === "p" && !keepPs.has(c)),
        );
        partRowCount = keepPs.size;
      }

      // Retain only comments referenced inside this split part
      let partCmtsRoot: XmlElement | null = null;
      if (origCmts.size > 0) {
        const refCids = new Set<string>();
        for (const node of findAllDescendants(partRoot)) {
          if (COMMENT_MARKER_TAGS.has(localTag(node.tag))) {
            const cid = (getAttr(node, "w:id") ?? "").trim();
            if (cid && origCmts.has(cid)) refCids.add(cid);
          }
        }
        if (refCids.size > 0) {
          partCmtsRoot = newCommentsRoot();
          for (const cid of [...refCids].sort(
            (a, b) => (Number.parseInt(a, 10) || 0) - (Number.parseInt(b, 10) || 0),
          )) {
            partCmtsRoot.children.push(cloneXmlElement(origCmts.get(cid)!.xmlEl));
          }
        }
      }

      // Update top title paragraph if present
      if (pBody && pTbl) {
        const topP = childElements(pBody, "p").find(
          (pEl) => getParagraphPlainText(pEl).trim().length > 0,
        );
        if (topP) {
          const { baseTitle } = parseTitleAndPart(
            getParagraphPlainText(topP).trim(),
            wf.fileName,
          );
          if (baseTitle) {
            setCleanTopTitleParagraph(
              topP,
              `${baseTitle}-${String(pIdx + 1).padStart(2, "0")}`,
            );
          }
        }
      }

      const partFname = `${subFolderName}-${String(pIdx + 1).padStart(2, "0")}-三语稿-${dtStr}.docx`;
      const relPath = `${subFolderName}/${partFname}`;
      const partBytes = await packageCleanedDocxBytes(
        wfEntries,
        partRoot,
        partCmtsRoot,
      );
      generatedFiles.push({
        relativePath: relPath,
        fileName: partFname,
        bytes: partBytes,
        kind: "split_part",
        groupTitle: subFolderName,
        rowCount: partRowCount,
      });
      log(
        `   ✅ Part ${String(pIdx + 1).padStart(2, "0")}/${String(kParts).padStart(2, "0")}（行 ${uS + 1}..${uE}）-> ${relPath}`,
      );
    }
  }

  prog(
    100,
    `批量拆 part 完成！共拆分 ${articleFolders.length} 篇（输出 ${generatedFiles.length} 份分part文档）`,
  );
  return {
    files: generatedFiles,
    articleFolders,
    unmatchedArticles,
  };
}

// ---------------- 11. Gemini Structured AI Span Alignment Adapter ----------------

export function createGeminiPartSpanAligner(
  callStructured: <T>(payload: {
    model: string;
    rotation?: "round_robin" | "failover";
    systemInstruction: string;
    userPrompt: string;
    jsonSchema: Record<string, unknown>;
  }) => Promise<T>,
  opts: { model: string; rotation?: "round_robin" | "failover" },
): PartAiSpanAligner {
  return async (items: AiCol3AlignRequestItem[]): Promise<Map<number, string>> => {
    const out = new Map<number, string>();
    const BATCH_SIZE = 10;

    for (let offset = 0; offset < items.length; offset += BATCH_SIZE) {
      const batch = items.slice(offset, offset + BATCH_SIZE);
      const systemInstruction = [
        "You are an expert multilingual typesetting style aligner for trilingual manuscripts.",
        "Each item contains an English paragraph (`enTagged`) with inline style tags:",
        "  - <BB>...</BB>: Blue + Bold (God's words / Scripture quotations)",
        "  - <BL>...</BL>: Blue only (unbolded outer quote marks, citations, or blue terms)",
        "  - <BD>...</BD>: Bold only (black bold terms or speakers)",
        "  - <RB>...</RB>: Red + Bold",
        "  - <RD>...</RD>: Red only",
        "Insert the EXACT corresponding tags (<BB>, <BL>, <BD>, <RB>, <RD>) into `targetPlain` so the target-language paragraph mirrors the English styling semantically.",
        "STRICT RULES:",
        "1. NEVER alter, add, delete, translate, or reorder a single character or space of `targetPlain` — stripping all XML tags from your `targetTagged` MUST equal `targetPlain` character-for-character!",
        "2. Do NOT bold narrative/bridge clauses outside quotes when English leaves them unstyled.",
        "3. Outer quotation marks (« », “ ”) and post-quote parenthetical citations (e.g. (The Word...)) must NEVER be bold (<BD>/<BB>/<RB>); if English colors them blue, use <BL>.",
      ].join("\n");

      const userPrompt = JSON.stringify(
        batch.map((b) => ({
          id: b.id,
          langCode: b.langCode,
          enTagged: b.enTagged,
          targetPlain: b.targetPlain,
        })),
      );

      const resp = await callStructured<{
        items: Array<{ id: number; targetTagged: string }>;
      }>({
        model: opts.model || "gemini-3.8-flash",
        rotation: opts.rotation ?? "round_robin",
        systemInstruction,
        userPrompt,
        jsonSchema: {
          type: "object",
          properties: {
            items: {
              type: "array",
              items: {
                type: "object",
                properties: {
                  id: { type: "integer" },
                  targetTagged: { type: "string" },
                },
                required: ["id", "targetTagged"],
              },
            },
          },
          required: ["items"],
        },
      });

      if (resp && Array.isArray(resp.items)) {
        for (const row of resp.items) {
          if (typeof row.id === "number" && typeof row.targetTagged === "string") {
            out.set(row.id, row.targetTagged);
          }
        }
      }
    }
    return out;
  };
}
