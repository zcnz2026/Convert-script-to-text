import { readXlsxAllSheets } from "../docx/script-table-reader";
import { stripEnglishPluralMarkers } from "./local-en-html-library";
import { normalizeLangKey, resolvePunctuationRule } from "./lang-presets";

export interface LanguageTypographySpec {
  langCode: string;
  fontFamily: string;
  titleHalfPt: number;
  bodyHalfPt: number;
  citationHalfPt: number;
  authorHalfPt: number;
  stripGreenFootnotes?: boolean;
  dropEnglishColumnOption?: boolean;
}

export interface LanguageSpecialRuleProfile {
  langCode: string;
  langName: string;
  rawNotes: string;
  periodQuoteNotes?: string;
  footnoteNotes?: string;
  fontNotes?: string;
  bibleNotes?: string;
  bibleSourceCommentRequired: boolean;
  jehovahNameCommentRequired: boolean;
  forbidAutoTruncate: boolean;
  fakeBoldCheckHint: boolean;
  stripGreenFootnotes: boolean;
  authorGenderPrefix?: { female: string; male: string };
}

const DEFAULT_TYPOGRAPHY: LanguageTypographySpec = {
  langCode: "default",
  fontFamily: "Times New Roman",
  titleHalfPt: 28, // 14pt 四号
  bodyHalfPt: 24, // 12pt 小四
  citationHalfPt: 21, // 10.5pt 五号
  authorHalfPt: 21,
};

function tSpec(
  langCode: string,
  fontFamily: string,
  opts?: Partial<Omit<LanguageTypographySpec, "langCode" | "fontFamily">>,
): [string, LanguageTypographySpec] {
  return [
    langCode,
    {
      ...DEFAULT_TYPOGRAPHY,
      langCode,
      fontFamily,
      ...opts,
    },
  ];
}

export const LANGUAGE_TYPOGRAPHY_TABLE: Record<string, LanguageTypographySpec> = Object.fromEntries([
  // Georgia (28/24/21)
  tSpec("es", "Georgia"),
  tSpec("pt", "Georgia"),
  tSpec("fr", "Georgia"),
  tSpec("it", "Georgia"),
  tSpec("pl", "Georgia", { stripGreenFootnotes: true }),
  tSpec("nl", "Georgia"),
  tSpec("tl", "Georgia"),
  tSpec("el", "Georgia"),
  tSpec("ro", "Georgia"),
  tSpec("bg", "Georgia"),
  tSpec("sr", "Georgia"),
  tSpec("hr", "Georgia"),
  tSpec("sw", "Georgia"),
  // Times New Roman (28/24/21)
  tSpec("en", "Times New Roman"),
  tSpec("vi", "Times New Roman"),
  tSpec("de", "Times New Roman"),
  tSpec("sk", "Times New Roman"),
  tSpec("hu", "Times New Roman"),
  tSpec("ru", "Times New Roman"),
  tSpec("id", "Times New Roman"),
  tSpec("mn", "Times New Roman", { stripGreenFootnotes: true }),
  // Arial
  tSpec("uk", "Arial", { stripGreenFootnotes: true }),
  tSpec("hmn", "Arial"),
  // Thai Angsana New 18 / 16 / 14 pt
  tSpec("th", "Angsana New", {
    titleHalfPt: 36,
    bodyHalfPt: 32,
    citationHalfPt: 28,
    authorHalfPt: 28,
  }),
  // Dedicated regional script fonts
  tSpec("hi", "Mangal"),
  tSpec("ne", "Mangal"),
  tSpec("my", "Myanmar Text"),
  tSpec("ar", "Simplified Arabic"),
  tSpec("he", "FrankRuehl"),
  tSpec("ko", "Malgun Gothic", { dropEnglishColumnOption: true }),
  tSpec("ja", "MS Mincho"),
  tSpec("ka", "Sylfaen"),
  tSpec("hy", "Noto Sans Armenian"),
  tSpec("km", "Khmer OS Siemreap"),
  tSpec("lo", "DokChampa"),
]);

export function getLanguageTypographySpec(langOrCode: string): LanguageTypographySpec {
  const rule = resolvePunctuationRule(langOrCode);
  return LANGUAGE_TYPOGRAPHY_TABLE[rule.langCode] ?? { ...DEFAULT_TYPOGRAPHY, langCode: rule.langCode };
}

export const BUILTIN_SPECIAL_PROFILES: LanguageSpecialRuleProfile[] = [
  {
    langCode: "en",
    langName: "英文",
    rawNotes: "【—】前后没有空格；涉及耶和华神名需批注确认",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: true,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "tl",
    langName: "菲语",
    rawNotes: "【—】前后没有空格；剧本里开头自带单撇号词如 ‘di / ‘yon 需批注处理",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "es",
    langName: "西语",
    rawNotes: "除基督教 LBLA 版本外圣经均需加星号；涉及耶和华神名需批注确认",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: true,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "pt",
    langName: "葡语",
    rawNotes: "摘自圣经网需留批注并注意耶和华神名；段尾省略保留完整观点时以句点结束",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: true,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "it",
    langName: "意大利语",
    rawNotes: "剧本竖直引号转蝌蚪引号；剧本配音括号删括号留内容；不涉及耶和华名用有版权圣经网",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: true,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "fr",
    langName: "法语",
    rawNotes: "coeur/soeur/boeuf 规范为 cœur/sœur/bœuf；Tout Puissant→Tout-Puissant；双引号 « » 前后空一格",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "de",
    langName: "德语",
    rawNotes: "德语不能自动截取半句：涉及神话截取时一律保留单篇完整原句并添加红字删除线截取批注",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: true,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "ro",
    langName: "罗马尼亚语",
    rawNotes: "ş→ș, ţ→ț 替换（前后不带空格）",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "pl",
    langName: "波兰语",
    rawNotes: "删除高亮绿色脚注；脚注不带 []；独立行神话摘自去括号；问号/叹号/省略号引出后补句点",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: true,
  },
  {
    langCode: "uk",
    langName: "乌克兰语",
    rawNotes: "删除高亮绿色脚注；圣经需注明【圣经网】或【译者翻译】；涉及耶和华神名留批注",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: true,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: true,
  },
  {
    langCode: "mn",
    langName: "蒙语",
    rawNotes: "脚注不带 []；做剧转文摘神话时删除高亮绿色脚注",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: true,
  },
  {
    langCode: "th",
    langName: "泰语",
    rawNotes: "字体 Angsana New 18/16/14；三空格换双空格；标题去 // 与 @；核查假加粗；圣经网需批注来源",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: true,
    stripGreenFootnotes: false,
  },
  {
    langCode: "my",
    langName: "缅甸语",
    rawNotes: "缅甸语数字与句号 ။；检测虚圈字符与正文连字符；省略号分开 3 点；12 点省略号用 ............",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "ne",
    langName: "尼泊尔语",
    rawNotes: "标题去 // 与 @ 留单空格；圣经章节用 -；核查假加粗；Win 下用 Mangal 字体",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: true,
    stripGreenFootnotes: false,
  },
  {
    langCode: "hi",
    langName: "印地语",
    rawNotes: "核查假加粗问题，确认该加粗的部分全部加粗",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: true,
    stripGreenFootnotes: false,
  },
  {
    langCode: "de",
    langName: "德语",
    rawNotes: "所有都不可以自己截取，需留批注交人工核对；章节用逗号分隔",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: true,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "hr",
    langName: "克罗地亚语",
    rawNotes: "保护年份后点号 2021.；检查摘自前多余标点 .[”’] (",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "sr",
    langName: "塞尔维亚语",
    rawNotes: "修正错误后双引号 ˮ → ”；作者国家名分阴阳性 Autor: / Autorka:",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
    authorGenderPrefix: { female: "Autorka:", male: "Autor:" },
  },
  {
    langCode: "el",
    langName: "希腊语",
    rawNotes: "文章双引号竖直转 « »；作者国家名前区分阴阳性 Της / Του",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
    authorGenderPrefix: { female: "Της", male: "Του" },
  },
  {
    langCode: "nl",
    langName: "荷兰语",
    rawNotes: "圣经摘自用全称且章节用连字符 -；必须批注经文来源（圣经网/译者翻译）；搜神话用段首/段中/段尾多点搜",
    bibleSourceCommentRequired: true,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "bg",
    langName: "保加利亚语",
    rawNotes: "圣经网破折号 – 统一改 —；无单引号，相邻双引号只留一个",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "lo",
    langName: "老挝语",
    rawNotes: "省略号用独立 3 点 ...；括号内句点移到括号外 .) → ).；括号内叹号留里面不补句点",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "ka",
    langName: "格鲁吉亚语",
    rawNotes: "经文连续节数用连接号无空格 მათე 24:27–28",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "he",
    langName: "希伯来语",
    rawNotes: "节与节之间用连字符 - 且顺序从左往右正序；人的回答句点放括号内",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
  {
    langCode: "ko",
    langName: "韩语",
    rawNotes: "多段神话摘自括号后加逗号；可选择移除英文列",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  },
];

export function parseSpecialPointsGrid(rows: string[][]): LanguageSpecialRuleProfile[] {
  if (rows.length < 2) return [];
  const hdr = (rows[0] || []).map((c) => c.trim());
  const colNotes = Math.max(1, hdr.findIndex((h) => /特殊注意点|易错点/.test(h)));
  const colPeriod = hdr.findIndex((h) => /句点与引号/.test(h));
  const colFoot = hdr.findIndex((h) => /脚注/.test(h));
  const colFont = hdr.findIndex((h) => /字体/.test(h));
  const colBible = hdr.findIndex((h) => /圣经/.test(h));

  const out: LanguageSpecialRuleProfile[] = [];
  for (let r = 1; r < rows.length; r += 1) {
    const row = rows[r] || [];
    const langRaw = (row[0] ?? "").trim();
    if (!langRaw) continue;
    const rule = resolvePunctuationRule(langRaw);
    const rawNotes = (row[colNotes] ?? "").trim();
    const periodQuoteNotes = colPeriod >= 0 ? (row[colPeriod] ?? "").trim() : "";
    const footnoteNotes = colFoot >= 0 ? (row[colFoot] ?? "").trim() : "";
    const fontNotes = colFont >= 0 ? (row[colFont] ?? "").trim() : "";
    const bibleNotes = colBible >= 0 ? (row[colBible] ?? "").trim() : "";
    const combined = `${rawNotes}\n${periodQuoteNotes}\n${footnoteNotes}\n${fontNotes}\n${bibleNotes}`;

    out.push({
      langCode: rule.langCode,
      langName: langRaw,
      rawNotes,
      ...(periodQuoteNotes ? { periodQuoteNotes } : {}),
      ...(footnoteNotes ? { footnoteNotes } : {}),
      ...(fontNotes ? { fontNotes } : {}),
      ...(bibleNotes ? { bibleNotes } : {}),
      bibleSourceCommentRequired: /批注.*圣经|圣经.*批注|注明来源|圣经网.*批注|译者翻译/.test(combined),
      jehovahNameCommentRequired: /耶和华/.test(combined),
      forbidAutoTruncate: /不可以自己截取|不可.*截取/.test(combined),
      fakeBoldCheckHint: /假加粗/.test(combined),
      stripGreenFootnotes: /高亮绿色的脚注要删掉/.test(combined),
    });
  }
  return out;
}

export async function parseSpecialPointsXlsx(bytes: Uint8Array): Promise<LanguageSpecialRuleProfile[]> {
  const sheets = await readXlsxAllSheets(bytes);
  if (sheets.length === 0) return [];
  const target =
    sheets.find((s) => /特殊点/.test(s.name)) ??
    sheets[0];
  return parseSpecialPointsGrid(target.rows);
}

export function resolveSpecialRuleProfile(
  langOrCode: string,
  customProfiles: LanguageSpecialRuleProfile[] = [],
): LanguageSpecialRuleProfile {
  const rule = resolvePunctuationRule(langOrCode);
  const code = normalizeLangKey(rule.langCode);
  const custom = customProfiles.find((p) => normalizeLangKey(p.langCode) === code);
  const builtin = BUILTIN_SPECIAL_PROFILES.find((p) => normalizeLangKey(p.langCode) === code);
  if (custom && builtin) {
    return {
      ...builtin,
      ...custom,
      rawNotes: custom.rawNotes || builtin.rawNotes,
      bibleSourceCommentRequired: custom.bibleSourceCommentRequired || builtin.bibleSourceCommentRequired,
      jehovahNameCommentRequired: custom.jehovahNameCommentRequired || builtin.jehovahNameCommentRequired,
      forbidAutoTruncate: custom.forbidAutoTruncate || builtin.forbidAutoTruncate,
      fakeBoldCheckHint: custom.fakeBoldCheckHint || builtin.fakeBoldCheckHint,
      stripGreenFootnotes: custom.stripGreenFootnotes || builtin.stripGreenFootnotes,
    };
  }
  if (custom) return custom;
  if (builtin) return builtin;
  return {
    langCode: code,
    langName: rule.langName,
    rawNotes: "",
    bibleSourceCommentRequired: false,
    jehovahNameCommentRequired: false,
    forbidAutoTruncate: false,
    fakeBoldCheckHint: false,
    stripGreenFootnotes: false,
  };
}

function matchCaseLigature(word: string, lowerTarget: string): string {
  if (!word) return lowerTarget;
  const first = word[0];
  if (first === first.toUpperCase() && first !== first.toLowerCase()) {
    return lowerTarget[0].toUpperCase() + lowerTarget.slice(1);
  }
  return lowerTarget;
}

export function applyLanguageSpecialCleanup(
  text: string,
  langOrCode: string,
  ctx: { isTitle?: boolean; isAuthor?: boolean; isBible?: boolean; isGodWords?: boolean; isHymnLine?: boolean } = {},
): string {
  let out = text ?? "";
  if (!out) return out;
  const code = resolvePunctuationRule(langOrCode).langCode;

  if (code === "en") {
    const sentinel = "\uE001";
    let s = stripEnglishPluralMarkers(out)
      .replace(/([\p{L}\p{N}])['ʼ]([\p{L}\p{N}])/gu, `$1${sentinel}$2`)
      .replace(/([sS])'(?=[\s,.;:!?)”"\]]|$)/g, `$1${sentinel}`);
    let dOpen = true;
    s = s.replace(/"/g, () => {
      const q = dOpen ? "“" : "”";
      dOpen = !dOpen;
      return q;
    });
    if (s.includes("'")) {
      let sOpen = true;
      s = s.replace(/'/g, () => {
        const q = sOpen ? "‘" : "’";
        sOpen = !sOpen;
        return q;
      });
    }
    out = s.split(sentinel).join("’").replace(/:\s*(?=“)/g, ": ");
  } else if (code === "ro") {
    out = out.replace(/ş/g, "ș").replace(/ţ/g, "ț").replace(/Ş/g, "Ș").replace(/Ţ/g, "Ț");
  } else if (code === "fr") {
    let inStraightQuote = false;
    let cleanedStraight = "";
    for (let i = 0; i < out.length; i += 1) {
      const ch = out[i];
      if (ch === '"') {
        if (!inStraightQuote) {
          inStraightQuote = true;
          cleanedStraight += "“";
          while (i + 1 < out.length && out[i + 1] === " ") i += 1;
        } else {
          cleanedStraight = cleanedStraight.replace(/ +$/, "");
          inStraightQuote = false;
          cleanedStraight += "”";
        }
      } else {
        cleanedStraight += ch;
      }
    }
    out = (inStraightQuote ? out : cleanedStraight)
      .replace(/\b(coeur)(s)?\b/gi, (_m, w: string, s: string | undefined) => `${matchCaseLigature(w, "cœur")}${s ?? ""}`)
      .replace(/\b(soeur)(s)?\b/gi, (_m, w: string, s: string | undefined) => `${matchCaseLigature(w, "sœur")}${s ?? ""}`)
      .replace(/\b(boeuf)(s)?\b/gi, (_m, w: string, s: string | undefined) => `${matchCaseLigature(w, "bœuf")}${s ?? ""}`)
      .replace(/\bTout Puissant\b/g, "Tout-Puissant")
      .replace(/([\p{L}])['ʼ]([\p{L}])/gu, "$1’$2")
      .replace(/(\b(?:[cdjlmnstCDJLMNST]|qu|Qu))['ʼ](?=[“"«])/gu, "$1’")
      .replace(/“\s+([^“”\n]+?)\s+”/g, "“$1”");
  } else if (code === "uk") {
    out = out.replace(/([\p{L}])['ʼ]([\p{L}])/gu, "$1’$2");
  } else if (code === "ko") {
    if (!ctx.isGodWords && !ctx.isHymnLine && !ctx.isBible) {
      out = out
        .replace(/전능하신\s*하나님이\s*말씀하셨다\./g, "전능하신 하나님께서 말씀하셨습니다.")
        .replace(/(?<!전능하신\s*)하나님이\s*말씀하셨다\./g, "하나님께서 말씀하셨습니다.")
        .replace(/주\s*예수님이\s*말씀하셨다\./g, "주 예수님께서 말씀하셨습니다.");
    }
  } else if (code === "ar") {
    // Ensure standard space after colon before opening quote in Arabic prose
    out = out.replace(/:\s*"(?=\S)/g, ': "');
  } else if (code === "bg") {
    if (ctx.isBible) {
      out = out.replace(/\s–\s/g, " — ").replace(/–/g, "—");
    }
    out = out.replace(/„{2,}/g, "„").replace(/“{2,}/g, "“");
  } else if (code === "th") {
    out = out.replace(/@/g, "");
    if (ctx.isTitle) {
      out = out.replace(/\/\//g, "").trim();
    }
    let dOpen = true;
    out = out.replace(/"/g, () => {
      const q = dOpen ? "“" : "”";
      dOpen = !dOpen;
      return q;
    });
    if (out.includes("'")) {
      let sOpen = true;
      out = out.replace(/'/g, () => {
        const q = sOpen ? "‘" : "’";
        sOpen = !sOpen;
        return q;
      });
    }
    out = out.replace(/ {3,}/g, "  ");
  } else if (code === "es" || code === "tl" || code === "vi" || code === "nl") {
    const sentinel = "\uE001";
    let s = out.replace(/([\p{L}\p{N}])['ʼ]([\p{L}\p{N}])/gu, `$1${sentinel}$2`);
    if (code === "tl") {
      // Preserve Tagalog word-initial apostrophe ('di, 'yon, 'to, 'pag) as left single quote ‘
      s = s.replace(/(^|[\s“"(])['ʼ](?=(?:di|yon|yun|to|yan|pag|ko|mo|nya)\b)/gi, "$1‘");
    }
    let dOpen = true;
    s = s.replace(/"/g, () => {
      const q = dOpen ? "“" : "”";
      dOpen = !dOpen;
      return q;
    });
    if (s.includes("'")) {
      let sOpen = true;
      s = s.replace(/'/g, () => {
        const q = sOpen ? "‘" : "’";
        sOpen = !sOpen;
        return q;
      });
    }
    out = s.split(sentinel).join("’").replace(/:\s*(?=“)/g, ": ");
  } else if (code === "ne") {
    if (ctx.isTitle) {
      out = out.replace(/\s*(?:\/\/|@)\s*/g, " ").replace(/\s{2,}/g, " ").trim();
    }
    if (ctx.isBible) {
      out = out.replace(/(\d)\s*[–—]\s*(\d)/g, "$1-$2");
    }
  } else if (code === "sr") {
    out = out.replace(/ˮ/g, "”");
  } else if (code === "it") {
    if (ctx.isAuthor) {
      out = out.replace(/^Di(\s+\p{Lu})/u, "di$1");
    }
    // 1. Convert Italian elision & intra-word straight apostrophes (dell'Ufficio, un'altra, po', d'"...") to curly ’
    out = out
      .replace(/([\p{L}])['ʼ]([\p{L}])/gu, "$1’$2")
      .replace(/(\b(?:[cdlmnstCDLMNST]|un|Un|po|Po|sant|Sant|bell|Bell|quell|Quell|quest|Quest|nessun|Nessun))['ʼ](?=[\s“"«‘,.!?;:]|$)/gu, "$1’");
    // 2. Convert straight double quotes to curly “...”
    let open = true;
    out = out.replace(/"/g, () => {
      const q = open ? "“" : "”";
      open = !open;
      return q;
    });
    // 3. Convert any remaining paired straight single quotes '...' to curly ‘...’
    if (out.includes("'")) {
      let sOpenFlag = true;
      out = out.replace(/'/g, () => {
        const q = sOpenFlag ? "‘" : "’";
        sOpenFlag = !sOpenFlag;
        return q;
      });
    }
    // 4. Ensure single space between colon and opening quote (e.g. ho riflettuto:“Perché -> ho riflettuto: “Perché)
    out = out.replace(/:\s*(?=“)/g, ": ");
  } else if (code === "el") {
    let open = true;
    out = out.replace(/"/g, () => {
      const q = open ? "«" : "»";
      open = !open;
      return q;
    });
  } else if (code === "lo") {
    out = out.replace(/\.\)/g, ").").replace(/…/g, "...");
  } else if (code === "nl" || code === "he") {
    if (ctx.isBible) {
      out = out.replace(/(\d)\s*[–—]\s*(\d)/g, "$1-$2");
    }
  } else if (code === "ka") {
    if (ctx.isBible) {
      out = out.replace(/(\d+)\s*[-–—]\s*(\d+)/g, "$1–$2");
    }
  } else if (code === "my" || code === "km") {
    out = out.replace(/…/g, "...");
  } else if (code === "hr") {
    // Preserve year dot like "2021." or "2021.," against accidental stripping
    out = out.replace(/\b((?:19|20)\d{2})\s+(?=[,;])/g, "$1.");
  }

  // Strip video-subtitle line-break marker "//" (never touching URLs like "https://") across all languages
  if (!ctx.isGodWords && /(?<!:)\/\//.test(out)) {
    out = out
      .replace(/(?<!:)\s*\/\/\s*/g, code === "th" || code === "ja" ? "" : " ")
      .replace(code === "th" ? / {3,}/g : / {2,}/g, code === "th" ? "  " : " ")
      .trim();
  }

  return out;
}

const MYANMAR_DOTTED_CIRCLE_RE = /\u25CC|(^|[\s“"‘'(])[\u102B-\u103E\u1060-\u109F]/u;
const TAGALOG_LEADING_APOS_RE = /(?:^|[\s“"(\[])[‘'](?:di|yon|yun|to|yan|pag|ko|mo|nya)\b/i;
const CROATIAN_EXTRA_PUNCT_BEFORE_CITE_RE = /\.[”’]\s*\(/;
const JEHOVAH_NAME_RE = /\b(?:Jehovah|YHWH|YHVH|Yahweh|Jehová|Jeová|Geova|Єгова)\b|耶和华/i;

export function collectLanguageSpecialComments(
  text: string,
  langOrCode: string,
  ctx: {
    isBible?: boolean;
    fromOnlineBible?: boolean;
    bibleSource?: string;
    isTruncated?: boolean;
    isGodWords?: boolean;
    customProfiles?: LanguageSpecialRuleProfile[];
  } = {},
): string[] {
  const profile = resolveSpecialRuleProfile(langOrCode, ctx.customProfiles);
  const code = profile.langCode;
  const comments: string[] = [];

  if (code === "my") {
    if (MYANMAR_DOTTED_CIRCLE_RE.test(text)) {
      comments.push("检测到缅甸语虚圈/孤立组合符，请译者核对拼写");
    }
    if (!ctx.isBible && /[-–—]/.test(text)) {
      comments.push("缅甸语正文出现连字符/破折号，请译者确认处理");
    }
  }

  if (code === "tl" && TAGALOG_LEADING_APOS_RE.test(text)) {
    comments.push("检测到菲语词首带撇号词（如 ‘di / ‘yon），请核对撇号方向与格式");
  }

  if (code === "hr" && CROATIAN_EXTRA_PUNCT_BEFORE_CITE_RE.test(text)) {
    comments.push("克罗地亚语摘自前疑似多余标点（.[”’] (），请核对");
  }

  if (profile.forbidAutoTruncate && ctx.isTruncated) {
    comments.push(`${profile.langName}不可自动截取，请人工核对并处理`);
  }

  if (profile.fakeBoldCheckHint && ctx.isGodWords) {
    comments.push(`${profile.langName}请核查“假加粗”问题，确认神话加粗样式正确`);
  }

  if (ctx.isBible) {
    if (ctx.fromOnlineBible) {
      comments.push("此经文摘自在线圣经网（库中缺失），请核对版权与用词");
    } else if (profile.bibleSourceCommentRequired) {
      const srcNote = ctx.bibleSource ? `（来源：${ctx.bibleSource}）` : "（请标注【圣经网】或【译者翻译】）";
      comments.push(`${profile.langName}圣经摘自需注明经文来源${srcNote}`);
    }
    if (profile.jehovahNameCommentRequired && JEHOVAH_NAME_RE.test(text)) {
      comments.push("经文涉及耶和华神名，请确认是否按本语种规范改神名");
    }
  }

  return [...new Set(comments)];
}
