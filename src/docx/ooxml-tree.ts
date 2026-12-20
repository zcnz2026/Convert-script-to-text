export interface XmlElement {
  kind: "element";
  tag: string;
  attrs: Array<[string, string]>;
  children: XmlNode[];
}

export interface XmlText {
  kind: "text";
  text: string;
}

export type XmlNode = XmlElement | XmlText;

const MAX_XML_CHARS = 48 * 1024 * 1024;
const DTD_RE = /<!\s*(?:DOCTYPE|ENTITY)\b/i;
const ILLEGAL_XML10_RE = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g;

export function stripIllegalXmlChars(s: string): string {
  return (s || "").replace(ILLEGAL_XML10_RE, "");
}

export function decodeXmlEntities(s: string): string {
  if (!s || !s.includes("&")) return s || "";
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) => {
      const cp = Number.parseInt(hex, 16);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const cp = Number.parseInt(dec, 10);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

export function encodeXmlText(s: string): string {
  return stripIllegalXmlChars(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function encodeXmlAttr(s: string): string {
  return encodeXmlText(s).replace(/"/g, "&quot;");
}

export function localTag(tagOrAttr: string): string {
  const colon = tagOrAttr.indexOf(":");
  return colon >= 0 ? tagOrAttr.slice(colon + 1) : tagOrAttr;
}

export function nsPrefix(tagOrAttr: string): string {
  const colon = tagOrAttr.indexOf(":");
  return colon >= 0 ? tagOrAttr.slice(0, colon) : "";
}

export function el(
  tag: string,
  attrs: Array<[string, string]> = [],
  children: XmlNode[] = [],
): XmlElement {
  return { kind: "element", tag, attrs: [...attrs], children: [...children] };
}

export function txt(text: string): XmlText {
  return { kind: "text", text };
}

export function cloneXmlElement(node: XmlElement): XmlElement {
  return {
    kind: "element",
    tag: node.tag,
    attrs: node.attrs.map(([k, v]) => [k, v]),
    children: node.children.map((ch) =>
      ch.kind === "element" ? cloneXmlElement(ch) : { kind: "text", text: ch.text },
    ),
  };
}

export function getAttr(node: XmlElement, name: string): string | undefined {
  for (const [k, v] of node.attrs) {
    if (k === name) return v;
  }
  const wantLocal = localTag(name);
  if (!name.includes(":")) {
    for (const [k, v] of node.attrs) {
      if (localTag(k) === wantLocal && !k.startsWith("xmlns")) return v;
    }
  }
  return undefined;
}

export function setAttr(node: XmlElement, name: string, value: string): void {
  for (let i = 0; i < node.attrs.length; i += 1) {
    if (node.attrs[i][0] === name) {
      node.attrs[i][1] = value;
      return;
    }
  }
  node.attrs.push([name, value]);
}

export function removeAttr(node: XmlElement, name: string): boolean {
  const idx = node.attrs.findIndex(([k]) => k === name);
  if (idx >= 0) {
    node.attrs.splice(idx, 1);
    return true;
  }
  return false;
}

export function childElements(node: XmlElement, localNameFilter?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const ch of node.children) {
    if (ch.kind === "element") {
      if (!localNameFilter || localTag(ch.tag) === localNameFilter) {
        out.push(ch);
      }
    }
  }
  return out;
}

export function findFirstChild(node: XmlElement, localNameFilter: string): XmlElement | undefined {
  for (const ch of node.children) {
    if (ch.kind === "element" && localTag(ch.tag) === localNameFilter) {
      return ch;
    }
  }
  return undefined;
}

export function findAllDescendants(node: XmlElement, localNameFilter?: string): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (cur: XmlElement) => {
    for (const ch of cur.children) {
      if (ch.kind === "element") {
        if (!localNameFilter || localTag(ch.tag) === localNameFilter) {
          out.push(ch);
        }
        walk(ch);
      }
    }
  };
  walk(node);
  return out;
}

export function walkElementsWithParents(
  root: XmlElement,
  visitor: (elNode: XmlElement, parent: XmlElement | null) => void,
): void {
  const walk = (cur: XmlElement, parent: XmlElement | null) => {
    visitor(cur, parent);
    for (const ch of [...cur.children]) {
      if (ch.kind === "element") {
        walk(ch, cur);
      }
    }
  };
  walk(root, null);
}

export function getElementDirectText(node: XmlElement): string {
  let s = "";
  for (const ch of node.children) {
    if (ch.kind === "text") s += ch.text;
  }
  return s;
}

export function setElementDirectText(node: XmlElement, value: string): void {
  node.children = value.length > 0 ? [{ kind: "text", text: value }] : [];
}

export function getParagraphPlainText(p: XmlElement): string {
  const ts = findAllDescendants(p, "t");
  let s = "";
  for (const tNode of ts) {
    s += getElementDirectText(tNode);
  }
  return s;
}

export function getCellPlainText(tc: XmlElement): string {
  return childElements(tc, "p")
    .map((p) => getParagraphPlainText(p))
    .join("\n");
}

function parseAttributes(attrChunk: string): Array<[string, string]> {
  const attrs: Array<[string, string]> = [];
  const attrRe = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(attrChunk)) !== null) {
    const val = m[2] !== undefined ? m[2] : (m[3] ?? "");
    attrs.push([m[1], decodeXmlEntities(val)]);
  }
  return attrs;
}

export function parseSafeOoxml(xmlInput: string | Uint8Array): XmlElement {
  const xml =
    typeof xmlInput === "string"
      ? xmlInput
      : new TextDecoder("utf-8").decode(xmlInput);
  if (xml.length > MAX_XML_CHARS) {
    throw new Error("OpenXML 内容体积超过 48MB 安全上限");
  }
  if (DTD_RE.test(xml)) {
    throw new Error("检测到不安全的 XML DOCTYPE/ENTITY 声明，已拒绝解析");
  }

  const stack: XmlElement[] = [];
  let root: XmlElement | null = null;
  let pos = 0;
  const n = xml.length;

  // Strip UTF-8 BOM if present
  if (pos < n && xml.charCodeAt(pos) === 0xfeff) {
    pos += 1;
  }

  while (pos < n) {
    const lt = xml.indexOf("<", pos);
    if (lt === -1) {
      const trailing = xml.slice(pos);
      if (stack.length > 0 && trailing) {
        stack[stack.length - 1].children.push({
          kind: "text",
          text: decodeXmlEntities(trailing),
        });
      }
      break;
    }

    if (lt > pos && stack.length > 0) {
      const rawTxt = xml.slice(pos, lt);
      // Preserve exact text inside <w:t>, <w:delText>, <w:instrText>; ignore inter-tag formatting whitespace outside leaf text elements
      const parentLocal = localTag(stack[stack.length - 1].tag);
      if (
        parentLocal === "t" ||
        parentLocal === "delText" ||
        parentLocal === "instrText" ||
        rawTxt.trim().length > 0
      ) {
        stack[stack.length - 1].children.push({
          kind: "text",
          text: decodeXmlEntities(rawTxt),
        });
      }
    }

    if (xml.startsWith("<?", lt)) {
      const endPi = xml.indexOf("?>", lt + 2);
      if (endPi === -1) throw new Error("XML 解析失败：未闭合的处理指令");
      pos = endPi + 2;
      continue;
    }

    if (xml.startsWith("<!--", lt)) {
      const endCmt = xml.indexOf("-->", lt + 4);
      if (endCmt === -1) throw new Error("XML 解析失败：未闭合的注释");
      pos = endCmt + 3;
      continue;
    }

    if (xml.startsWith("<![CDATA[", lt)) {
      const endCdata = xml.indexOf("]]>", lt + 9);
      if (endCdata === -1) throw new Error("XML 解析失败：未闭合的 CDATA");
      if (stack.length > 0) {
        stack[stack.length - 1].children.push({
          kind: "text",
          text: xml.slice(lt + 9, endCdata),
        });
      }
      pos = endCdata + 3;
      continue;
    }

    // Find tag closing '>' respecting quoted attribute strings
    let gt = lt + 1;
    let quoteChar = "";
    while (gt < n) {
      const ch = xml[gt];
      if (quoteChar) {
        if (ch === quoteChar) quoteChar = "";
      } else if (ch === '"' || ch === "'") {
        quoteChar = ch;
      } else if (ch === ">") {
        break;
      }
      gt += 1;
    }
    if (gt >= n) {
      throw new Error("XML 解析失败：标签未闭合");
    }

    const inner = xml.slice(lt + 1, gt).trim();
    pos = gt + 1;
    if (!inner) continue;

    if (inner.startsWith("/")) {
      const closeName = inner.slice(1).trim();
      if (stack.length > 0) {
        const top = stack[stack.length - 1];
        if (top.tag === closeName || localTag(top.tag) === localTag(closeName)) {
          stack.pop();
        }
      }
      continue;
    }

    const selfClosing = inner.endsWith("/");
    const body = selfClosing ? inner.slice(0, -1).trim() : inner;
    const spMatch = /\s/.exec(body);
    const tagName = spMatch ? body.slice(0, spMatch.index) : body;
    const attrPart = spMatch ? body.slice(spMatch.index + 1) : "";
    const node: XmlElement = {
      kind: "element",
      tag: tagName,
      attrs: attrPart ? parseAttributes(attrPart) : [],
      children: [],
    };

    if (stack.length > 0) {
      stack[stack.length - 1].children.push(node);
    } else if (!root) {
      root = node;
    }

    if (!selfClosing) {
      stack.push(node);
    }
  }

  if (!root) {
    throw new Error("XML 解析失败：未找到根元素");
  }
  return root;
}

export function serializeOoxml(root: XmlElement, includeDeclaration = true): string {
  const parts: string[] = [];
  if (includeDeclaration) {
    parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
  }

  const writeNode = (node: XmlNode) => {
    if (node.kind === "text") {
      parts.push(encodeXmlText(node.text));
      return;
    }
    parts.push("<", node.tag);
    for (const [k, v] of node.attrs) {
      parts.push(" ", k, '="', encodeXmlAttr(v), '"');
    }
    if (node.children.length === 0) {
      parts.push("/>");
      return;
    }
    parts.push(">");
    for (const ch of node.children) {
      writeNode(ch);
    }
    parts.push("</", node.tag, ">");
  };

  writeNode(root);
  return parts.join("");
}

export function serializeOoxmlBytes(root: XmlElement, includeDeclaration = true): Uint8Array {
  return new TextEncoder().encode(serializeOoxml(root, includeDeclaration));
}

// ---------------- Strict ECMA-376 Schema Ordering & OOXML Integrity ----------------

export const PPR_TAG_ORDER: Record<string, number> = Object.fromEntries(
  [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
  ].map((name, idx) => [name, idx]),
);

export const RPR_TAG_ORDER: Record<string, number> = Object.fromEntries(
  [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
  ].map((name, idx) => [name, idx]),
);

export const TCPR_TAG_ORDER: Record<string, number> = Object.fromEntries(
  [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
    "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
    "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
  ].map((name, idx) => [name, idx]),
);

export const TBLPR_TAG_ORDER: Record<string, number> = Object.fromEntries(
  [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription", "tblPrChange",
  ].map((name, idx) => [name, idx]),
);

export const SECTPR_TAG_ORDER: Record<string, number> = Object.fromEntries(
  [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
  ].map((name, idx) => [name, idx]),
);

export function sortElementChildrenByOrder(
  parent: XmlElement,
  orderMap: Record<string, number>,
): void {
  if (parent.children.length <= 1) return;
  const indexed = parent.children.map((ch, idx) => ({
    ch,
    idx,
    rank: ch.kind === "element" ? (orderMap[localTag(ch.tag)] ?? 900) : 999,
  }));
  indexed.sort((a, b) => (a.rank !== b.rank ? a.rank - b.rank : a.idx - b.idx));
  parent.children = indexed.map((x) => x.ch);
}

export function upsertOrderedChild(
  parent: XmlElement,
  tagNameWithPrefix: string,
  orderMap: Record<string, number>,
): XmlElement {
  const loc = localTag(tagNameWithPrefix);
  const existing = findFirstChild(parent, loc);
  if (existing) return existing;
  const created = el(tagNameWithPrefix);
  const targetRank = orderMap[loc] ?? 900;
  let inserted = false;
  for (let i = 0; i < parent.children.length; i += 1) {
    const ch = parent.children[i];
    if (ch.kind === "element" && (orderMap[localTag(ch.tag)] ?? 900) > targetRank) {
      parent.children.splice(i, 0, created);
      inserted = true;
      break;
    }
  }
  if (!inserted) parent.children.push(created);
  return created;
}

const STANDARD_NAMESPACES: Record<string, string> = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
};

const EXT_WORD_PREFIXES = new Set([
  "w14", "w15", "w16", "w16cid", "w16cex", "w16cur", "w16sdtdh", "w16se", "wp14",
]);

export function sanitizeDocumentOoxmlTree(
  docRoot: XmlElement,
  validHyperlinkRids?: Set<string>,
): void {
  // 1. Strip Word extension attributes (w14:paraId, w14:textId, w:rsid*) on w:* elements
  walkElementsWithParents(docRoot, (node) => {
    const nodePrefix = nsPrefix(node.tag);
    if (nodePrefix === "w") {
      node.attrs = node.attrs.filter(([ak]) => {
        const ap = nsPrefix(ak);
        const al = localTag(ak);
        if (EXT_WORD_PREFIXES.has(ap)) return false;
        if (ap === "w" && al.startsWith("rsid")) return false;
        return true;
      });
    }
  });

  // 2. Unwrap <w:hyperlink> whose r:id is missing from document.xml.rels
  if (validHyperlinkRids) {
    let changed = true;
    while (changed) {
      changed = false;
      walkElementsWithParents(docRoot, (node) => {
        for (let i = 0; i < node.children.length; i += 1) {
          const ch = node.children[i];
          if (ch.kind === "element" && localTag(ch.tag) === "hyperlink") {
            const rid = getAttr(ch, "r:id") ?? "";
            if (rid && !validHyperlinkRids.has(rid)) {
              node.children.splice(i, 1, ...ch.children);
              changed = true;
              break;
            }
          }
        }
      });
    }
  }

  // 3. Clean hidden (_GoBack, _Hlk*, _Toc*) & orphaned half-bookmarks, renumber uniquely
  const bmStarts = new Map<string, Array<{ parent: XmlElement; el: XmlElement }>>();
  const bmEnds = new Map<string, Array<{ parent: XmlElement; el: XmlElement }>>();

  walkElementsWithParents(docRoot, (node) => {
    const kept: XmlNode[] = [];
    for (const ch of node.children) {
      if (ch.kind === "element") {
        const lt = localTag(ch.tag);
        if (lt === "bookmarkStart") {
          const bid = getAttr(ch, "w:id") ?? "";
          const bname = getAttr(ch, "w:name") ?? "";
          if (!bid || bname.startsWith("_")) {
            continue;
          }
          const arr = bmStarts.get(bid) ?? [];
          arr.push({ parent: node, el: ch });
          bmStarts.set(bid, arr);
        } else if (lt === "bookmarkEnd") {
          const bid = getAttr(ch, "w:id") ?? "";
          if (!bid) continue;
          const arr = bmEnds.get(bid) ?? [];
          arr.push({ parent: node, el: ch });
          bmEnds.set(bid, arr);
        }
      }
      kept.push(ch);
    }
    node.children = kept;
  });

  const allBids = new Set([...bmStarts.keys(), ...bmEnds.keys()]);
  let nextBmId = 1;
  for (const bid of [...allBids].sort()) {
    const sList = bmStarts.get(bid) ?? [];
    const eList = bmEnds.get(bid) ?? [];
    if (sList.length === 1 && eList.length === 1) {
      const nid = String(nextBmId++);
      setAttr(sList[0].el, "w:id", nid);
      setAttr(eList[0].el, "w:id", nid);
    } else {
      for (const item of [...sList, ...eList]) {
        item.parent.children = item.parent.children.filter((c) => c !== item.el);
      }
    }
  }

  // 4. Unique wp:docPr id across inline drawings
  let nextDocPrId = 1;
  for (const dp of findAllDescendants(docRoot, "docPr")) {
    setAttr(dp, "id", String(nextDocPrId++));
  }

  // 5. Strict ECMA-376 child element order on pPr, rPr, tcPr, tblPr, sectPr
  for (const ppr of findAllDescendants(docRoot, "pPr")) {
    sortElementChildrenByOrder(ppr, PPR_TAG_ORDER);
  }
  for (const rpr of findAllDescendants(docRoot, "rPr")) {
    sortElementChildrenByOrder(rpr, RPR_TAG_ORDER);
  }
  for (const tcpr of findAllDescendants(docRoot, "tcPr")) {
    sortElementChildrenByOrder(tcpr, TCPR_TAG_ORDER);
  }
  for (const tblpr of findAllDescendants(docRoot, "tblPr")) {
    sortElementChildrenByOrder(tblpr, TBLPR_TAG_ORDER);
  }
  for (const sectpr of findAllDescendants(docRoot, "sectPr")) {
    sortElementChildrenByOrder(sectpr, SECTPR_TAG_ORDER);
  }

  // 6. Ensure every namespace prefix actually used in tree is declared on docRoot,
  //    and prune undeclared prefixes from mc:Ignorable so Word never warns "无法读取的内容"!
  const declaredPrefixes = new Set<string>();
  for (const [ak] of docRoot.attrs) {
    if (ak.startsWith("xmlns:")) {
      declaredPrefixes.add(ak.slice(6));
    }
  }
  const usedPrefixes = new Set<string>();
  walkElementsWithParents(docRoot, (node) => {
    const tp = nsPrefix(node.tag);
    if (tp && tp !== "xml") usedPrefixes.add(tp);
    for (const [ak] of node.attrs) {
      if (ak === "mc:Ignorable" || ak.startsWith("xmlns")) continue;
      const ap = nsPrefix(ak);
      if (ap && ap !== "xml") usedPrefixes.add(ap);
    }
  });
  for (const up of usedPrefixes) {
    if (!declaredPrefixes.has(up) && STANDARD_NAMESPACES[up]) {
      setAttr(docRoot, `xmlns:${up}`, STANDARD_NAMESPACES[up]);
      declaredPrefixes.add(up);
    }
  }

  const mcIg = getAttr(docRoot, "mc:Ignorable");
  if (mcIg !== undefined) {
    const kept = mcIg
      .split(/\s+/)
      .filter((p) => p && declaredPrefixes.has(p));
    if (kept.length > 0) {
      if (!declaredPrefixes.has("mc")) {
        setAttr(docRoot, "xmlns:mc", STANDARD_NAMESPACES.mc);
      }
      setAttr(docRoot, "mc:Ignorable", kept.join(" "));
    } else {
      removeAttr(docRoot, "mc:Ignorable");
    }
  }
}

export function disableTrackRevisionsInSettingsBytes(settingsBytes: Uint8Array): Uint8Array {
  try {
    const root = parseSafeOoxml(settingsBytes);
    let changed = false;
    walkElementsWithParents(root, (node) => {
      const before = node.children.length;
      node.children = node.children.filter(
        (ch) => !(ch.kind === "element" && localTag(ch.tag) === "trackRevisions"),
      );
      if (node.children.length !== before) changed = true;
    });
    return changed ? serializeOoxmlBytes(root) : settingsBytes;
  } catch {
    return settingsBytes;
  }
}

export function patchDocumentRelsBytes(
  relsBytes: Uint8Array | undefined,
  opts: {
    hasComments: boolean;
    existingEntryNamesLower: Set<string>;
  },
): { bytes: Uint8Array; validHyperlinkRids: Set<string> } {
  const validHyperlinkRids = new Set<string>();
  const root = relsBytes
    ? parseSafeOoxml(relsBytes)
    : el("Relationships", [
        ["xmlns", "http://schemas.openxmlformats.org/package/2006/relationships"],
      ]);

  const kept: XmlNode[] = [];
  let hasCommentsRel = false;
  let maxRidNum = 0;

  for (const ch of childElements(root, "Relationship")) {
    const id = getAttr(ch, "Id") ?? "";
    const rType = getAttr(ch, "Type") ?? "";
    const target = getAttr(ch, "Target") ?? "";
    const targetMode = (getAttr(ch, "TargetMode") ?? "").toLowerCase();
    const rTypeLow = rType.toLowerCase();
    const targetLow = target.toLowerCase();

    const mId = /^rId(\d+)$/i.exec(id);
    if (mId) {
      maxRidNum = Math.max(maxRidNum, Number.parseInt(mId[1], 10));
    }

    // Drop people & extended comment relationships
    if (
      targetLow.includes("people") ||
      rTypeLow.includes("/people") ||
      rTypeLow.includes("commentsextended") ||
      rTypeLow.includes("commentsids") ||
      rTypeLow.includes("commentsextensible")
    ) {
      continue;
    }

    if (rTypeLow.endsWith("/comments") || targetLow === "comments.xml") {
      if (!opts.hasComments) continue;
      hasCommentsRel = true;
      kept.push(ch);
      continue;
    }

    // Verify internal target exists in zip package
    if (targetMode !== "external" && target && !target.startsWith("#")) {
      const cleanRel = target.replace(/^\/+/, "").replace(/^word\//i, "");
      const fullPartLow = target.startsWith("/")
        ? target.slice(1).toLowerCase()
        : `word/${cleanRel}`.toLowerCase();
      if (!opts.existingEntryNamesLower.has(fullPartLow)) {
        continue;
      }
    }

    if (rTypeLow.endsWith("/hyperlink") && id) {
      validHyperlinkRids.add(id);
    }
    kept.push(ch);
  }

  if (opts.hasComments && !hasCommentsRel) {
    maxRidNum += 1;
    kept.push(
      el("Relationship", [
        ["Id", `rId${maxRidNum}`],
        [
          "Type",
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
        ],
        ["Target", "comments.xml"],
      ]),
    );
  }

  root.children = kept;
  return { bytes: serializeOoxmlBytes(root), validHyperlinkRids };
}

export function patchContentTypesBytes(
  ctBytes: Uint8Array | undefined,
  opts: { hasComments: boolean; existingEntryNamesLower: Set<string> },
): Uint8Array {
  const root = ctBytes
    ? parseSafeOoxml(ctBytes)
    : el("Types", [
        ["xmlns", "http://schemas.openxmlformats.org/package/2006/content-types"],
      ]);

  const kept: XmlNode[] = [];
  let hasRelsDefault = false;
  let hasXmlDefault = false;
  let hasDocOverride = false;
  let hasCommentsOverride = false;

  for (const ch of root.children) {
    if (ch.kind !== "element") continue;
    const lt = localTag(ch.tag);
    if (lt === "Default") {
      const ext = (getAttr(ch, "Extension") ?? "").toLowerCase();
      if (ext === "rels") hasRelsDefault = true;
      if (ext === "xml") hasXmlDefault = true;
      kept.push(ch);
    } else if (lt === "Override") {
      const pn = getAttr(ch, "PartName") ?? "";
      const pnLow = pn.toLowerCase();
      if (
        pnLow === "/word/people.xml" ||
        pnLow.includes("/word/commentsextended") ||
        pnLow.includes("/word/commentsids") ||
        pnLow.includes("/word/commentsextensible")
      ) {
        continue;
      }
      if (pnLow === "/word/comments.xml") {
        if (!opts.hasComments) continue;
        hasCommentsOverride = true;
        kept.push(ch);
        continue;
      }
      if (pnLow === "/word/document.xml") {
        hasDocOverride = true;
        kept.push(ch);
        continue;
      }
      const zipKey = pnLow.replace(/^\/+/, "");
      if (zipKey && !opts.existingEntryNamesLower.has(zipKey)) {
        continue;
      }
      kept.push(ch);
    }
  }

  if (!hasRelsDefault) {
    kept.unshift(
      el("Default", [
        ["Extension", "rels"],
        ["ContentType", "application/vnd.openxmlformats-package.relationships+xml"],
      ]),
    );
  }
  if (!hasXmlDefault) {
    kept.unshift(
      el("Default", [
        ["Extension", "xml"],
        ["ContentType", "application/xml"],
      ]),
    );
  }
  if (!hasDocOverride) {
    kept.push(
      el("Override", [
        ["PartName", "/word/document.xml"],
        [
          "ContentType",
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        ],
      ]),
    );
  }
  if (opts.hasComments && !hasCommentsOverride) {
    kept.push(
      el("Override", [
        ["PartName", "/word/comments.xml"],
        [
          "ContentType",
          "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        ],
      ]),
    );
  }

  root.children = kept;
  return serializeOoxmlBytes(root);
}
