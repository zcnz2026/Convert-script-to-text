import type { ArticleCatalogEntry, ArticleParagraph, LanguageCatalog } from "./catalog-types";
import { resolvePunctuationRule } from "./lang-presets";

const ZH_NUM_TO_ARABIC: Record<string, number> = {
  一: 1,
  二: 2,
  三: 3,
  四: 4,
  五: 5,
  六: 6,
  七: 7,
  八: 8,
  九: 9,
  十: 10,
};

const ARABIC_TO_ZH_VOL: Record<number, string> = {
  1: "卷一",
  2: "卷二",
  3: "卷三",
  4: "卷四",
  5: "卷五",
  6: "卷六",
  7: "卷七",
  8: "卷八",
  9: "卷九",
  10: "卷十",
};

const VOL_DEFAULT_META: Record<number, { zhVolTitle: string; enVolTitle: string; enRoman: string }> = {
  1: { zhVolTitle: "神的显现与作工", enVolTitle: "The Appearance and Work of God", enRoman: "I" },
  2: { zhVolTitle: "关于认识神", enVolTitle: "On Knowing God", enRoman: "II" },
  3: { zhVolTitle: "末世基督座谈纪要", enVolTitle: "The Discourses of Christ of the Last Days", enRoman: "III" },
  4: { zhVolTitle: "揭示敌基督", enVolTitle: "Exposing Antichrists", enRoman: "IV" },
  5: { zhVolTitle: "带领工人的职责", enVolTitle: "The Responsibilities of Leaders and Workers", enRoman: "V" },
  6: { zhVolTitle: "关于追求真理", enVolTitle: "On the Pursuit of the Truth", enRoman: "VI" },
  7: { zhVolTitle: "关于追求真理", enVolTitle: "On the Pursuit of the Truth", enRoman: "VII" },
};

/**
 * Strips translator singular/plural markers `(s)` and `(pl)` (including full-width brackets)
 * from English Scripture / God's words and dialogue (e.g. `you(s)` -> `you`, `your(s)` -> `your`, `you(pl)` -> `you`).
 */
export function stripEnglishPluralMarkers(text: string): string {
  if (!text) return text;
  return text
    // 1. Pronoun + optional whitespace + (s)/(pl): you(s), your(s), You (pl), yourselves(pl)
    .replace(/\b(you|your|yours|yourself|yourselves)[ \t]*[（(]\s*(?:s|pl)\.?\s*[)）]/gi, "$1")
    // 2. Adjacent (s)(pl) or word-attached (pl) / (s) translator markers: your(s), person(pl)
    .replace(/([A-Za-z])[（(]\s*pl\.?\s*[)）]/gi, "$1")
    .replace(/\b([Yy]ou|[Yy]our|[Yy]ours)(?:[（(]\s*(?:s|pl)\.?\s*[)）])+/g, "$1")
    // 3. Standalone `(s)(pl)` sequence if ever present
    .replace(/[（(]\s*s\s*[)）]\s*[（(]\s*pl\s*[)）]/gi, "");
}

/**
 * Decodes raw bytes of a Microsoft Word exported `.html` / `.htm` file,
 * supporting UTF-8, UTF-16 BOM, and GB2312 / GBK / GB18030 (`charset=gb2312`).
 */
export function decodeWordHtmlBytes(bytes: Uint8Array): string {
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder("utf-8").decode(bytes.subarray(3));
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  }
  const headProbe = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(4096, bytes.length)));
  if (/charset\s*=\s*["']?(?:gb2312|gbk|gb18030)/i.test(headProbe)) {
    return new TextDecoder("gb18030").decode(bytes);
  }
  const utf8Text = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  // Fallback to GB18030 if replacement chars appear near the top
  if (utf8Text.slice(0, 4000).includes("\uFFFD")) {
    return new TextDecoder("gb18030").decode(bytes);
  }
  return utf8Text;
}

function decodeHtmlEntities(raw: string): string {
  return raw
    .replace(/&nbsp;/gi, " ")
    .replace(/&ldquo;/gi, "“")
    .replace(/&rdquo;/gi, "”")
    .replace(/&lsquo;/gi, "‘")
    .replace(/&rsquo;/gi, "’")
    .replace(/&mdash;/gi, "—")
    .replace(/&ndash;/gi, "–")
    .replace(/&hellip;/gi, "…")
    .replace(/&middot;/gi, "·")
    .replace(/&bull;/gi, "•")
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const cp = Number.parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex: string) => {
      const cp = Number.parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : "";
    })
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&amp;/gi, "&");
}

function cleanTdParagraphs(tdHtml: string, isChinese: boolean): string[] {
  // Remove Word comment anchors/references, scripts, styles, and footnote refs
  const cleanedHtml = tdHtml
    .replace(/<a\b[^>]*class=["']?msocomanchor["']?[^>]*>[\s\S]*?<\/a>/gi, "")
    .replace(/<span\b[^>]*class=["']?MsoCommentReference["']?[^>]*>[\s\S]*?<\/span>/gi, "")
    .replace(/<!\[if[^\]]*\]>[\s\S]*?<!\[endif\]>/gi, "")
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "");

  // Split by block boundaries (<p>, <h1..6>, <div>) while keeping inline <span> seamless (NO extra spaces!)
  const blocks = cleanedHtml
    .replace(/<br\s*\/?>/gi, "\n")
    .split(/<\/(?:p|h[1-6]|div|li)>/gi);

  const paras: string[] = [];
  for (const b of blocks) {
    // Word soft-wraps HTML source lines inside <p> with \r\n:
    // For Chinese, line breaks between CJK characters inside <p> must NOT insert spaces;
    // For English, line breaks between words inside <p> collapse to a single space.
    let noTags = b.replace(/<[^>]+>/g, "");
    noTags = decodeHtmlEntities(noTags);
    if (isChinese) {
      noTags = noTags
        .replace(/([\u3000-\u9fff\uff00-\uffef“”‘’《》])\r?\n\s*([\u3000-\u9fff\uff00-\uffef“”‘’《》])/g, "$1$2")
        .replace(/\s+/g, " ")
        .trim();
    } else {
      noTags = stripEnglishPluralMarkers(noTags.replace(/\s+/g, " ").trim());
    }
    if (noTags) {
      paras.push(noTags);
    }
  }
  return paras;
}

export interface SerializedEnHtmlArticle {
  docUrl: string;
  volNum: number;
  zhTitle: string;
  enTitle: string;
  zhBracketCite: string;
  enBracketCite: string;
  enDashCite: string;
  paragraphs: Array<{ chinese: string; english: string }>;
}

export interface ParsedEnHtmlLibraryData {
  folderPath?: string;
  fileNames: string[];
  articles: SerializedEnHtmlArticle[];
}

function inferInitialVolumeFromFileName(fileName: string): number {
  if (/卷七/.test(fileName) && !/带领工人的职责/.test(fileName)) return 7;
  if (/带领工人的职责/.test(fileName)) return 5;
  if (/揭示敌基督|卷四/.test(fileName)) return 4;
  if (/末世基督座谈纪要|卷三/.test(fileName)) return 3;
  if (/卷六/.test(fileName)) return 6;
  if (/关于认识神|卷二/.test(fileName) && !/神的显现与作工/.test(fileName)) return 2;
  return 1;
}

function detectVolumeSwitch(zh: string, en: string, fileName: string, currentVol: number): number | null {
  const zClean = zh.replace(/\s+/g, "");
  const firstLineZh = zh.split(/\n/)[0]?.replace(/\s+/g, "") ?? "";
  const mVolZh = /^第([一二三四五六七八九十])卷$/.exec(zClean) || /^第([一二三四五六七八九十])卷$/.exec(firstLineZh);
  if (mVolZh && ZH_NUM_TO_ARABIC[mVolZh[1]]) {
    return ZH_NUM_TO_ARABIC[mVolZh[1]];
  }
  const mVolEn = /^Volume\s+(\d+|I|II|III|IV|V|VI|VII)$/i.exec(en.trim());
  if (mVolEn) {
    const map: Record<string, number> = { i: 1, ii: 2, iii: 3, iv: 4, v: 5, vi: 6, vii: 7 };
    const v = map[mVolEn[1].toLowerCase()] ?? Number.parseInt(mVolEn[1], 10);
    if (v >= 1 && v <= 10) return v;
  }
  if (zClean === "神的显现与作工" || /^The Appearance and Work of God$/i.test(en.trim())) return 1;
  if (zClean === "关于认识神" && /^On Knowing God$/i.test(en.trim())) return 2;
  if (zClean === "末世基督座谈纪要" || /^The Discourses of Christ of the Last Days$/i.test(en.trim())) return 3;
  if (zClean === "揭示敌基督" || /^Exposing Antichrists$/i.test(en.trim())) return 4;
  if (/^带领工人的职责[（(]一[)）]$/.test(firstLineZh) && currentVol !== 5) return 5;
  if (zClean === "关于追求真理" && /^On the Pursuit of the Truth$/i.test(en.trim())) {
    if (/卷七|04_/.test(fileName) || currentVol === 5 || currentVol === 7) return 7;
    return 6;
  }
  if (/^(?:怎样追求真理|什么是追求真理)[（(]/u.test(firstLineZh)) {
    if (/卷七|04_/.test(fileName) || currentVol === 5 || currentVol === 7) return 7;
    if (/卷六|02_/.test(fileName) || currentVol === 3 || currentVol === 6) return 6;
  }
  return null;
}

function isTopLevelArticleHeadingForVolume(
  vol: number,
  td0Html: string,
  zhParas: string[],
  enParas: string[],
): { zhTitle: string; enTitle: string } | null {
  const firstZh = (zhParas[0] ?? "").trim();
  const firstZhNoSp = firstZh.replace(/\s+/g, "");
  const firstEn = (enParas[0] ?? "").trim();
  if (!firstZh) return null;

  // Vol 5: strictly 带领工人的职责（N）
  if (vol === 5) {
    if (/^带领工人的职责[（(][一二三四五六七八九十百\d]+[)）]$/.test(firstZhNoSp)) {
      return { zhTitle: firstZhNoSp, enTitle: firstEn };
    }
    return null;
  }

  // Vol 6 & Vol 7: strictly 什么是追求真理（N） / 怎样追求真理（N） / 写在前面的话
  if (vol === 6 || vol === 7) {
    if (/^(?:什么是追求真理|怎样追求真理)[（(][一二三四五六七八九十百\d]+[)）]$/.test(firstZhNoSp) || firstZhNoSp === "写在前面的话") {
      return { zhTitle: firstZhNoSp, enTitle: firstEn };
    }
    return null;
  }

  // Vol 4: strictly 第一条..第十二条 / 附篇一..附篇N / 写在前面的话
  if (vol === 4) {
    if (
      /^第[一二三四五六七八九十百]+条(?:[\s　]|$)/.test(firstZh) ||
      /^附篇[一二三四五六七八九十百\d]/.test(firstZhNoSp) ||
      firstZhNoSp === "写在前面的话"
    ) {
      return { zhTitle: firstZh, enTitle: firstEn };
    }
    return null;
  }

  // Vol 2: strictly 写在前面的话, 怎样认识神的性情与神作工要达到的果效, 神的作工、神的性情与神自己 一..三, 独一无二的神自己 一..十, 附篇
  if (vol === 2) {
    if (
      firstZhNoSp === "写在前面的话" ||
      firstZhNoSp === "怎样认识神的性情与神作工要达到的果效" ||
      /^神的作工、神的性情与神自己[一二三四五六七八九十]+$/.test(firstZhNoSp) ||
      /^独一无二的神自己[一二三四五六七八九十]+$/.test(firstZhNoSp) ||
      /^附篇/.test(firstZhNoSp)
    ) {
      return { zhTitle: firstZh, enTitle: firstEn };
    }
    return null;
  }

  // Vol 1 & Vol 3: general heading detection (1-line heading, not internal numbered outline)
  if (zhParas.length === 1 && enParas.length <= 1 && isHeadingRow(td0Html, firstZh, firstEn)) {
    if (!isInternalSubOutlineHeading(firstZh, firstEn)) {
      return { zhTitle: firstZh, enTitle: firstEn };
    }
  }
  return null;
}

function isPureMetaSkipRow(zh: string, en: string): boolean {
  const z = zh.replace(/\s+/g, "");
  if (!z && !en) return true;
  if (z === "话在肉身显现" || /^The Word Appears in the Flesh$/i.test(en)) return true;
  if (/^第[一二三四五六七八九十]+卷$/.test(z)) return true;
  if (/^第[一二三四五六七八九十]+部分$/.test(z)) return true;
  if (/^[（(]\d{4}年\d{1,2}月/.test(z)) return true;
  if (z === "圣灵向众教会的说话") return true;
  if (z === "目录" || /^Contents$/i.test(en)) return true;
  return false;
}

function isHeadingRow(td0Html: string, zh: string, en: string): boolean {
  const z = zh.trim();
  const zNoSp = z.replace(/\s+/g, "");
  if (!z || z.length > 85) return false;
  // Body sentences ending with period/question/exclamation (except titles ending with `？` when centered/heading)
  const hasH = /<h[1-4]\b/i.test(td0Html);
  const isCentered = /align=center|text-align:\s*center/i.test(td0Html);
  const hasLargeFont = /font-size:\s*(?:13\.5|14|15|16|18|20|22|24)(?:\.0)?pt/i.test(td0Html);
  if (/[。！]$/.test(z) && !hasH && !isCentered && !hasLargeFont) return false;
  if (hasH || isCentered || hasLargeFont) return true;

  // Well-known chapter patterns even when styled as 12pt bold or plain heading row (e.g. Vol. 2 / Vol. 4 / Vol. 5)
  if (/^第[一二三四五六七八九十百]+篇$/.test(zNoSp) && /^Chapter\s+\d+$/i.test(en.trim())) return true;
  if (/^附篇[一二三四五六七八九十]/.test(zNoSp) && /^Appendix/i.test(en.trim())) return true;
  if (/^(?:带领工人的职责|怎样追求真理|什么是追求真理)[（(][一二三四五六七八九十百\d]+[)）]$/.test(zNoSp)) return true;
  if (/^第[一二三四五六七八九十]+条[\s　]/.test(z) && /^Item\s+/i.test(en.trim())) return true;
  if (
    /<b>/i.test(td0Html) &&
    z.length <= 36 &&
    !/[。，；：]$/.test(z) &&
    en.length > 0 &&
    en.length <= 140 &&
    !/[.!?;:]$/.test(en.trim())
  ) {
    return true;
  }
  return false;
}

function isInternalSubOutlineHeading(zh: string, en: string): boolean {
  const z = zh.trim();
  const e = en.trim();
  // Numbered outline items inside an article (e.g. "1．行政工作" / "I. Administrative Work", "（2）...", "④...")
  if (/^(?:\d+\s*[．.]|[（(]\d+[)）]|[①②③④⑤⑥⑦⑧⑨⑩])\s*\S/.test(z)) return true;
  if (/^(?:[IVX]+\.|[A-Z]\.|[0-9]+\.)\s+/.test(e) && !/^Chapter\s+\d+/i.test(e)) return true;
  if (z === "附" || /^Supplement:?$/i.test(e) || /^附[\s　]+/.test(z)) return true;
  return false;
}

/**
 * Parses a single Word-exported Chinese-English HTML compilation file into structured articles & paragraphs.
 */
export function parseWordHtmlCompilation(htmlText: string, fileName: string): SerializedEnHtmlArticle[] {
  const mainHtml = htmlText.split(/<div\s+style=['"]mso-element:comment-list['"]/i)[0] ?? htmlText;
  const trRegex = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
  const tdRegex = /<td\b[^>]*>([\s\S]*?)<\/td>/gi;

  let currentVol = inferInitialVolumeFromFileName(fileName);
  let vol1SubGroupZh = "";
  let vol1SubGroupEn = "";

  const articles: SerializedEnHtmlArticle[] = [];
  let currentArticle: SerializedEnHtmlArticle | null = null as SerializedEnHtmlArticle | null;
  const getCurArticle = (): SerializedEnHtmlArticle | null => currentArticle;
  let seq = 0;

  const startArticle = (zhTitle: string, enTitle: string) => {
    const cleanZhT = zhTitle.replace(/\s+/g, " ").trim();
    const cleanEnT = stripEnglishPluralMarkers(enTitle.replace(/\s+/g, " ").trim());
    if (!cleanZhT && !cleanEnT) return;

    const meta = VOL_DEFAULT_META[currentVol] ?? {
      zhVolTitle: "",
      enVolTitle: "",
      enRoman: String(currentVol),
    };
    const zhVolLabel = ARABIC_TO_ZH_VOL[currentVol] ?? `卷${currentVol}`;

    const isNumberedChapter = /^第[一二三四五六七八九十百]+篇$/.test(cleanZhT.replace(/\s+/g, ""));
    const zhTitleWithSub =
      currentVol === 1 && vol1SubGroupZh && (isNumberedChapter || cleanZhT === "内容简介")
        ? `${vol1SubGroupZh}・${cleanZhT.replace(/\s+/g, "")}`
        : cleanZhT;
    const enTitleWithSub =
      currentVol === 1 && vol1SubGroupEn && (/^Chapter\s+\d+$/i.test(cleanEnT) || /^Introduction$/i.test(cleanEnT))
        ? `${vol1SubGroupEn}, ${cleanEnT}`
        : cleanEnT;

    const zhBracketCite = meta.zhVolTitle
      ? `《话・${zhVolLabel}　${meta.zhVolTitle}・${zhTitleWithSub}》`
      : `《话・${zhVolLabel}・${zhTitleWithSub}》`;
    const enCore = meta.enVolTitle
      ? `The Word, Vol. ${currentVol}. ${meta.enVolTitle}. ${enTitleWithSub}`
      : `The Word, Vol. ${currentVol}. ${enTitleWithSub}`;

    seq += 1;
    currentArticle = {
      docUrl: `local-en-html://v${currentVol}/${encodeURIComponent(fileName)}#${seq}`,
      volNum: currentVol,
      zhTitle: zhTitleWithSub,
      enTitle: enTitleWithSub,
      zhBracketCite,
      enBracketCite: `(${enCore})`,
      enDashCite: `—${enCore}`,
      paragraphs: [],
    };
    articles.push(currentArticle);
  };

  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRegex.exec(mainHtml)) !== null) {
    const trInner = trMatch[1];
    tdRegex.lastIndex = 0;
    const td0M = tdRegex.exec(trInner);
    const td1M = tdRegex.exec(trInner);
    if (!td0M || !td1M) continue;

    const zhParas = cleanTdParagraphs(td0M[1], true);
    const enParas = cleanTdParagraphs(td1M[1], false);
    const zhJoined = zhParas.join("\n").trim();
    const enJoined = enParas.join("\n").trim();
    if (!zhJoined && !enJoined) continue;

    const switchedVol = detectVolumeSwitch(zhJoined, enJoined, fileName, currentVol);
    if (switchedVol !== null) {
      currentVol = switchedVol;
      if (switchedVol !== 1) {
        vol1SubGroupZh = "";
        vol1SubGroupEn = "";
      }
      // Note: headings like "带领工人的职责（一）" or "怎样追求真理（一）" are BOTH a volume switch AND an article title!
      const zNoSp = zhJoined.replace(/\s+/g, "");
      if (
        zNoSp === "神的显现与作工" ||
        zNoSp === "关于认识神" ||
        zNoSp === "末世基督座谈纪要" ||
        zNoSp === "揭示敌基督" ||
        zNoSp === "关于追求真理" ||
        /^第[一二三四五六七八九十]+卷$/.test(zNoSp)
      ) {
        continue;
      }
    }

    if (isPureMetaSkipRow(zhJoined, enJoined)) continue;

    const zNoSp = zhJoined.replace(/\s+/g, "");
    if (currentVol === 1) {
      if (zNoSp === "基督起初的发表") {
        vol1SubGroupZh = "基督起初的发表";
        vol1SubGroupEn = "Utterances of Christ in the Beginning";
        continue;
      }
      if (zNoSp === "神向全宇的说话") {
        vol1SubGroupZh = "神向全宇的说话";
        vol1SubGroupEn = "God’s Words to the Entire Universe";
        continue;
      }
      if (/^附篇[“"]?神向全宇的说话[”"]?的奥秘揭示$/.test(zNoSp)) {
        vol1SubGroupZh = "“神向全宇的说话”的奥秘揭示";
        vol1SubGroupEn = "The Unveiling of the Mysteries of “God’s Words to the Entire Universe”";
        continue;
      }
      if (zNoSp === "第三部分" || /^Part Three$/i.test(enJoined)) {
        vol1SubGroupZh = "";
        vol1SubGroupEn = "";
        continue;
      }
    }

    const topHeading = isTopLevelArticleHeadingForVolume(currentVol, td0M[1], zhParas, enParas);
    if (topHeading) {
      const cur = getCurArticle();
      if (
        cur &&
        cur.paragraphs.length === 0 &&
        /^附篇[一二三四五六七八九十]$/.test(cur.zhTitle.replace(/\s+/g, ""))
      ) {
        cur.zhTitle = `${cur.zhTitle}　${topHeading.zhTitle}`;
        cur.enTitle = `${cur.enTitle.replace(/[:\s]+$/, "")}: ${topHeading.enTitle}`;
        const meta = VOL_DEFAULT_META[currentVol];
        const zhVolLabel = ARABIC_TO_ZH_VOL[currentVol] ?? `卷${currentVol}`;
        cur.zhBracketCite = meta
          ? `《话・${zhVolLabel}　${meta.zhVolTitle}・${cur.zhTitle}》`
          : `《话・${zhVolLabel}・${cur.zhTitle}》`;
        const enCore = meta
          ? `The Word, Vol. ${currentVol}. ${meta.enVolTitle}. ${cur.enTitle}`
          : `The Word, Vol. ${currentVol}. ${cur.enTitle}`;
        cur.enBracketCite = `(${enCore})`;
        cur.enDashCite = `—${enCore}`;
        continue;
      }
      startArticle(topHeading.zhTitle, topHeading.enTitle);
      if (zhParas.length > 1) {
        for (let k = 1; k < zhParas.length; k += 1) {
          getCurArticle()!.paragraphs.push({
            chinese: zhParas[k],
            english: enParas[k] ?? "",
          });
        }
      }
      continue;
    }

    if (!getCurArticle()) {
      startArticle("正文", "Main Text");
    }

    if (zhParas.length === enParas.length && zhParas.length > 1) {
      for (let k = 0; k < zhParas.length; k += 1) {
        getCurArticle()!.paragraphs.push({
          chinese: zhParas[k],
          english: enParas[k],
        });
      }
    } else {
      getCurArticle()!.paragraphs.push({
        chinese: zhParas.join("\n"),
        english: enParas.join("\n"),
      });
    }
  }

  return articles.filter((a) => a.paragraphs.length > 0);
}

/**
 * Builds or augments an English `LanguageCatalog` from parsed local HTML compilation data.
 */
export function buildEnglishCatalogFromHtmlData(
  data: ParsedEnHtmlLibraryData,
  existing?: LanguageCatalog,
): LanguageCatalog {
  const articles: ArticleCatalogEntry[] = existing ? [...existing.articles] : [];
  const articleDocsCache = existing
    ? new Map<string, ArticleParagraph[]>(existing.articleDocsCache)
    : new Map<string, ArticleParagraph[]>();

  // Group paragraphs by volume as a corpus-wide fallback cache so even Vol. 4 short titles or unindexed sub-headings resolve 100%!
  const byVol = new Map<number, ArticleParagraph[]>();

  for (const item of data.articles) {
    const paras: ArticleParagraph[] = item.paragraphs.map((p) => ({
      chinese: p.chinese,
      english: p.english,
      target: p.english,
    }));
    articleDocsCache.set(item.docUrl, paras);

    const volList = byVol.get(item.volNum) ?? [];
    volList.push(...paras);
    byVol.set(item.volNum, volList);

    articles.push({
      zhTitle: item.zhTitle,
      enTitle: item.enTitle,
      targetTitle: item.enTitle,
      zhSubtitleCite: `——${item.zhBracketCite}`,
      zhBracketCite: item.zhBracketCite,
      targetCite: item.enDashCite,
      targetBracketCite: item.enBracketCite,
      docUrl: item.docUrl,
    });
  }

  for (const [volNum, volParas] of byVol.entries()) {
    articleDocsCache.set(`local-en-html://volume-all/${volNum}`, volParas);
  }

  return {
    langName: existing?.langName || "英文",
    rule: existing?.rule ?? resolvePunctuationRule("英文"),
    articles,
    citations: existing?.citations ?? [],
    specialCitations: existing?.specialCitations ?? [],
    idioms: existing?.idioms ?? [],
    bibleEntries: existing?.bibleEntries ?? [],
    onlineBibleEntries: existing?.onlineBibleEntries ?? [],
    catholicBibleEntries: existing?.catholicBibleEntries ?? [],
    hymns: existing?.hymns ?? [],
    hymnCollectionDocUrl: existing?.hymnCollectionDocUrl,
    commonFixedTerms: existing?.commonFixedTerms ?? new Map(),
    godSaysText: existing?.godSaysText || "Almighty God says:",
    lordsPrayer: existing?.lordsPrayer ?? [],
    lordsPrayerFullText: existing?.lordsPrayerFullText,
    rosterEntries: existing?.rosterEntries ?? [],
    digitMap: existing?.digitMap,
    articleDocsCache,
    fellowshipDocsCache: existing?.fellowshipDocsCache ?? new Map(),
  };
}
