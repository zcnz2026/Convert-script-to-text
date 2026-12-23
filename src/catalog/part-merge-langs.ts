export interface PartMergeLangEntry {
  code: string;
  name: string;
  keywords: string[];
  font: string;
  triPrefix?: string;
  favorite?: boolean;
  titlePt?: number;
  bodyPt?: number;
  citationPt?: number;
  linePt?: number;
}

export interface ResolvedPartMergeTypography {
  font: string;
  titleSz: number; // half-points (default 28 = 14pt)
  bodySz: number; // half-points (default 24 = 12pt)
  citationSz: number; // half-points (default 21 = 10.5pt)
  lineDxa: number; // twentieths of a point (default 400 = 20pt)
}

export const AUTO_PART_LANG_LABEL = "AUTO - 自动识别（按目录/文件名/字符）";

export const DEFAULT_TITLE_PT = 14;
export const DEFAULT_BODY_PT = 12;
export const DEFAULT_CITATION_PT = 10.5;
export const DEFAULT_LINE_PT = 20;

export const COMMON_STANDARD_FONTS: string[] = [
  "Georgia",
  "Times New Roman",
  "Arial",
  "Angsana New",
  "Malgun Gothic",
  "Myanmar Text",
  "Leelawadee UI",
  "DokChampa",
  "Simplified Arabic",
  "FrankRuehl",
  "Mangal",
  "Noto Sans Armenian",
  "Sylfaen",
  "MS Mincho",
];

const CODE_ALIASES: Record<string, string> = {
  PO: "PL",
  UA: "UK",
  EL: "GR",
  FIL: "TL",
  FP: "TL",
  IN: "ID",
  KR: "KO",
  CR: "HT",
  HM: "HMN",
  VN: "VI",
};

export const DEFAULT_PART_MERGE_LANGUAGES: PartMergeLangEntry[] = [
  { code: "FR", name: "法语", keywords: ["法语", "中英法"], font: "Georgia" },
  { code: "PT", name: "葡萄牙语", keywords: ["葡萄牙语", "葡语", "中英葡"], font: "Georgia" },
  { code: "ES", name: "西班牙语", keywords: ["西班牙语", "西语", "中英西"], font: "Georgia" },
  { code: "DE", name: "德语", keywords: ["德语", "中英德"], font: "Times New Roman" },
  { code: "IT", name: "意大利语", keywords: ["意大利语", "意语", "意大利", "中英意"], font: "Georgia" },
  { code: "GR", name: "希腊语", keywords: ["希腊语", "腊语", "希腊", "中英腊"], font: "Georgia" },
  { code: "RU", name: "俄语", keywords: ["俄语", "中英俄"], font: "Times New Roman" },
  { code: "UK", name: "乌克兰语", keywords: ["乌克兰语", "乌语", "乌克兰", "中英乌"], font: "Arial" },
  { code: "KO", name: "韩语", keywords: ["韩语", "朝鲜语", "中韩", "中英韩", "KR"], font: "Malgun Gothic" },
  { code: "JA", name: "日语", keywords: ["日语", "日本语", "中英日"], font: "" },
  {
    code: "TH",
    name: "泰语",
    keywords: ["泰语", "中英泰"],
    font: "Angsana New",
    titlePt: 18,
    bodyPt: 16,
    citationPt: 14,
  },
  { code: "VI", name: "越南语", keywords: ["越南语", "越语", "越南", "中英越"], font: "Times New Roman" },
  { code: "ID", name: "印尼语", keywords: ["印尼语", "印度尼西亚语", "印尼", "中英印尼"], font: "Times New Roman" },
  { code: "MS", name: "马来语", keywords: ["马来语", "中英马来", "中英马"], font: "" },
  { code: "TL", name: "塔加洛语", keywords: ["塔加洛语", "他加禄语", "菲律宾语", "菲语", "中英塔", "中英菲", "FP"], font: "Georgia" },
  { code: "MY", name: "缅甸语", keywords: ["缅甸语", "缅语", "缅甸", "中英缅"], font: "Myanmar Text" },
  { code: "KM", name: "高棉语", keywords: ["高棉语", "高棉", "柬埔寨语", "柬语", "中英柬", "中英高棉"], font: "Leelawadee UI" },
  { code: "LO", name: "老挝语", keywords: ["老挝语", "老语", "老挝", "挝语", "中英老", "中英挝"], font: "DokChampa" },
  { code: "AR", name: "阿拉伯语", keywords: ["阿拉伯语", "阿语", "中英阿"], font: "Simplified Arabic" },
  { code: "TR", name: "土耳其语", keywords: ["土耳其语", "土语", "中英土"], font: "" },
  { code: "FA", name: "波斯语", keywords: ["波斯语", "中英波斯"], font: "" },
  { code: "HE", name: "希伯来语", keywords: ["希伯来语", "希伯来", "中英希伯来"], font: "FrankRuehl" },
  { code: "HI", name: "印地语", keywords: ["印地语", "中英印地"], font: "Mangal" },
  { code: "NE", name: "尼泊尔语", keywords: ["尼泊尔语", "尼泊尔", "尼语", "中英尼"], font: "Mangal" },
  { code: "UR", name: "乌尔都语", keywords: ["乌尔都语", "中英乌尔都"], font: "" },
  { code: "BN", name: "孟加拉语", keywords: ["孟加拉语", "中英孟"], font: "" },
  { code: "TA", name: "泰米尔语", keywords: ["泰米尔语", "中英泰米尔"], font: "" },
  { code: "PA", name: "旁遮普语", keywords: ["旁遮普语", "中英旁遮普"], font: "" },
  { code: "TE", name: "泰卢固语", keywords: ["泰卢固语", "中英泰卢固"], font: "" },
  { code: "MR", name: "马拉地语", keywords: ["马拉地语", "中英马拉地"], font: "" },
  { code: "PL", name: "波兰语", keywords: ["波兰语", "波语", "中英波", "PO"], font: "Georgia" },
  { code: "NL", name: "荷兰语", keywords: ["荷兰语", "荷兰", "荷语", "中英荷"], font: "Georgia" },
  { code: "RO", name: "罗马尼亚语", keywords: ["罗马尼亚语", "罗语", "罗马尼亚", "中英罗"], font: "Georgia" },
  { code: "CS", name: "捷克语", keywords: ["捷克语", "中英捷"], font: "" },
  { code: "SK", name: "斯洛伐克语", keywords: ["斯洛伐克语", "斯洛伐克", "中英斯洛伐克"], font: "Times New Roman" },
  { code: "HU", name: "匈牙利语", keywords: ["匈牙利语", "马扎尔语", "马扎尔", "匈语", "中英匈", "中英马扎尔"], font: "Times New Roman" },
  { code: "BG", name: "保加利亚语", keywords: ["保加利亚语", "保加利亚", "保语", "中英保"], font: "Georgia" },
  { code: "SR", name: "塞尔维亚语", keywords: ["塞尔维亚语", "塞尔维亚", "中英塞"], font: "Georgia" },
  { code: "HR", name: "克罗地亚语", keywords: ["克罗地亚语", "克罗地亚", "中英克"], font: "Georgia" },
  { code: "SL", name: "斯洛文尼亚语", keywords: ["斯洛文尼亚语", "斯洛文尼亚", "中英斯洛文尼亚"], font: "" },
  { code: "LT", name: "立陶宛语", keywords: ["立陶宛语", "立陶宛", "中英立", "中英立陶宛"], font: "Georgia" },
  { code: "SV", name: "瑞典语", keywords: ["瑞典语", "中英瑞"], font: "" },
  { code: "MN", name: "蒙古语", keywords: ["蒙古语", "蒙语", "中英蒙"], font: "Times New Roman" },
  { code: "HMN", name: "苗语", keywords: ["苗语", "中英苗"], font: "Georgia" },
  { code: "SW", name: "斯瓦希里语", keywords: ["斯瓦希里语", "斯瓦希里", "斯瓦西里语", "中英斯"], font: "Georgia" },
  { code: "HT", name: "克利奥语", keywords: ["克利奥语", "克利奥", "海地克里奥尔语", "克里奥尔语", "中英克利奥"], font: "Georgia" },
  { code: "AM", name: "阿姆哈拉语", keywords: ["阿姆哈拉语", "中英阿姆"], font: "" },
  { code: "HY", name: "亚美尼亚语", keywords: ["亚美尼亚语", "亚美尼亚", "中英亚美尼亚"], font: "Noto Sans Armenian" },
  { code: "KA", name: "格鲁吉亚语", keywords: ["格鲁吉亚语", "格鲁吉亚", "中英格鲁吉亚"], font: "Sylfaen" },
];

const DEFAULT_BY_CODE: Record<string, PartMergeLangEntry> = Object.fromEntries(
  DEFAULT_PART_MERGE_LANGUAGES.map((e) => [e.code, e]),
);

export function cloneDefaultPartMergeLanguages(): PartMergeLangEntry[] {
  return DEFAULT_PART_MERGE_LANGUAGES.map((e) => ({
    ...e,
    keywords: [...e.keywords],
  }));
}

export function mergeWithDefaultPartMergeLanguages(
  saved?: PartMergeLangEntry[] | null,
): PartMergeLangEntry[] {
  if (!saved || saved.length === 0) {
    return cloneDefaultPartMergeLanguages();
  }
  const out: PartMergeLangEntry[] = [];
  const seen = new Set<string>();
  for (const raw of saved) {
    const code = (raw.code || "").trim().toUpperCase();
    if (!code || seen.has(code)) continue;
    seen.add(code);
    const def = DEFAULT_BY_CODE[code] ?? (CODE_ALIASES[code] ? DEFAULT_BY_CODE[CODE_ALIASES[code]] : undefined);
    const name = (raw.name || def?.name || code).trim();
    const kws = [...new Set([name, ...(raw.keywords || []), ...(def?.keywords || [])].map((k) => k.trim()).filter(Boolean))];
    out.push({
      code,
      name,
      keywords: kws,
      font: raw.font !== undefined ? raw.font.trim() : (def?.font ?? ""),
      ...(raw.triPrefix ? { triPrefix: raw.triPrefix.trim() } : {}),
      favorite: Boolean(raw.favorite),
      ...(raw.titlePt ?? def?.titlePt ? { titlePt: raw.titlePt ?? def?.titlePt } : {}),
      ...(raw.bodyPt ?? def?.bodyPt ? { bodyPt: raw.bodyPt ?? def?.bodyPt } : {}),
      ...(raw.citationPt ?? def?.citationPt ? { citationPt: raw.citationPt ?? def?.citationPt } : {}),
      ...(raw.linePt ?? def?.linePt ? { linePt: raw.linePt ?? def?.linePt } : {}),
    });
  }
  for (const def of DEFAULT_PART_MERGE_LANGUAGES) {
    if (!seen.has(def.code)) {
      out.push({ ...def, keywords: [...def.keywords] });
    }
  }
  return out;
}

export function resolveCanonicalPartLangCode(
  rawCodeOrLabel: string,
  entries: PartMergeLangEntry[] = DEFAULT_PART_MERGE_LANGUAGES,
): string {
  const stripped = (rawCodeOrLabel || "")
    .replace(/^(?:[★☆⏱⭐📌•·\ufe0f\u200b]+\s*)+/u, "")
    .trim();
  if (!stripped || /^AUTO(?:\b|\s|-)/i.test(stripped)) {
    return "AUTO";
  }
  if (stripped.includes(" - ")) {
    const lhs = stripped.split(" - ", 1)[0].replace(/[^A-Za-z0-9_-]/g, "").toUpperCase();
    return lhs || "AUTO";
  }
  const up = stripped.toUpperCase();
  for (const e of entries) {
    if (
      e.code === up ||
      e.name === stripped ||
      e.keywords.includes(stripped) ||
      e.keywords.some((k) => k.toUpperCase() === up)
    ) {
      return e.code;
    }
  }
  const canon = CODE_ALIASES[up];
  if (canon && entries.some((e) => e.code === canon)) {
    return canon;
  }
  return stripped.replace(/[^A-Za-z0-9_-]/g, "").toUpperCase() || "AUTO";
}

export function getPartMergeLangTypography(
  code: string,
  entries: PartMergeLangEntry[] = DEFAULT_PART_MERGE_LANGUAGES,
): ResolvedPartMergeTypography {
  const c = (code || "").trim().toUpperCase();
  let matched: PartMergeLangEntry | undefined;
  if (c && c !== "AUTO") {
    matched =
      entries.find((e) => e.code.toUpperCase() === c) ??
      (CODE_ALIASES[c] ? entries.find((e) => e.code.toUpperCase() === CODE_ALIASES[c]) : undefined) ??
      entries.find((e) => e.keywords.some((k) => k.toUpperCase() === c));
  }
  const def = c && c !== "AUTO" ? (DEFAULT_BY_CODE[c] ?? (CODE_ALIASES[c] ? DEFAULT_BY_CODE[CODE_ALIASES[c]] : undefined)) : undefined;
  const font = matched !== undefined ? matched.font : (def?.font ?? "");
  const titlePt = matched?.titlePt ?? def?.titlePt ?? DEFAULT_TITLE_PT;
  const bodyPt = matched?.bodyPt ?? def?.bodyPt ?? DEFAULT_BODY_PT;
  const citationPt = matched?.citationPt ?? def?.citationPt ?? DEFAULT_CITATION_PT;
  const linePt = matched?.linePt ?? def?.linePt ?? DEFAULT_LINE_PT;

  return {
    font: (font || "").trim(),
    titleSz: Math.round(titlePt * 2),
    bodySz: Math.round(bodyPt * 2),
    citationSz: Math.round(citationPt * 2),
    lineDxa: Math.round((linePt > 0 ? linePt : DEFAULT_LINE_PT) * 20),
  };
}

export function getPartMergeTriPrefix(
  code: string,
  entries: PartMergeLangEntry[] = DEFAULT_PART_MERGE_LANGUAGES,
): string {
  const c = (code || "").trim().toUpperCase();
  if (!c || c === "AUTO") return "中英外";
  const all = [...entries, ...DEFAULT_PART_MERGE_LANGUAGES.filter((d) => !entries.some((e) => e.code === d.code))];
  const candidates = CODE_ALIASES[c] ? [c, CODE_ALIASES[c]] : [c];
  for (const tc of candidates) {
    const e = all.find((x) => x.code === tc);
    if (e) {
      if (e.triPrefix?.trim()) return e.triPrefix.trim();
      const triKws = e.keywords.map((k) => k.trim()).filter((k) => k.startsWith("中英"));
      if (triKws.length > 0) {
        triKws.sort((a, b) => a.length - b.length);
        return triKws[0];
      }
      const nm = e.name.trim();
      if (nm.endsWith("语") && nm.length >= 2) {
        const core = nm.slice(0, -1);
        return core.length <= 2 ? `中英${core}` : `中英${core[0]}`;
      }
      return `中英${c}`;
    }
  }
  return `中英${c}`;
}

function keywordMatchesHint(kw: string, hintText: string): boolean {
  if (!kw) return false;
  if (/^[\x00-\x7F]+$/.test(kw)) {
    const esc = kw.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return new RegExp(`(?<![A-Za-z])${esc}(?![A-Za-z])`).test(hintText);
  }
  return hintText.includes(kw);
}

export function detectPartLangCodeFromHint(
  hintText: string,
  entries: PartMergeLangEntry[] = DEFAULT_PART_MERGE_LANGUAGES,
): string {
  // Strip story titles after placeholder `中英X_32_...` so country names inside titles
  // (e.g. `中英X_32_印度尼西亚・雅加达...docx` or `中英X_33_意大利...docx`) never false-match.
  const s = (hintText || "")
    .replace(/中英[XxＸｘ][_\-\s]+(?:\d+[_\-\s]+)?(?:.*?\.docx(?=\s|$)|.*$)/gi, " ")
    .trim();
  if (!s) return "";

  let bestCode = "";
  let bestNonAscii = -1;
  let bestLen = -1;
  let bestNegIdx = -999999;

  entries.forEach((e, idx) => {
    for (const rawKw of e.keywords) {
      const kw = (rawKw || "").trim();
      if (!kw) continue;
      if (keywordMatchesHint(kw, s)) {
        const nonAscii = /^[\x00-\x7F]+$/.test(kw) ? 0 : 1;
        const len = kw.length;
        const negIdx = -idx;
        if (
          nonAscii > bestNonAscii ||
          (nonAscii === bestNonAscii && len > bestLen) ||
          (nonAscii === bestNonAscii && len === bestLen && negIdx > bestNegIdx)
        ) {
          bestNonAscii = nonAscii;
          bestLen = len;
          bestNegIdx = negIdx;
          bestCode = e.code;
        }
      }
    }
  });

  if (bestCode && bestNonAscii === 1) {
    return bestCode;
  }

  const knownCodes: Record<string, string> = { EN: "EN" };
  for (const e of entries) knownCodes[e.code] = e.code;
  for (const [alias, canon] of Object.entries(CODE_ALIASES)) {
    if (!knownCodes[alias] && (knownCodes[canon] || DEFAULT_BY_CODE[canon])) {
      knownCodes[alias] = canon;
    }
  }

  const tokenRe = /(?:^|[\s[(\\/])(?:ok)?([A-Za-z]{2,4})(?=[_\]-])/g;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(s)) !== null) {
    const raw = m[1];
    if (raw !== raw.toUpperCase()) continue;
    const prefixBefore = s.slice(0, m.index);
    if (raw === "HY" && /(?:^|[\s_])(?:in|LS)$/i.test(prefixBefore)) continue;
    if (knownCodes[raw]) return knownCodes[raw];
  }

  const leadM = /^(?:ok)?\[?([A-Za-z]{2,4})\]?[_\-\s]/.exec(s);
  if (leadM) {
    const raw = leadM[1];
    const up = raw.toUpperCase();
    if (knownCodes[up] && (raw === up || leadM[0].startsWith("["))) {
      return knownCodes[up];
    }
  }

  if ((s.includes("英文") || s.includes("英语")) && !/中英[^\s_/\-.,;()[\]【】]/.test(s)) {
    return "EN";
  }

  return bestCode;
}

export function detectLangCodeFromCol3Script(sampleText: string): string {
  if (!sampleText) return "";
  const counts: Record<string, number> = {};
  for (const ch of sampleText) {
    const cp = ch.codePointAt(0) ?? 0;
    if (cp >= 0x0e00 && cp <= 0x0e7f) counts.TH = (counts.TH ?? 0) + 1;
    else if (cp >= 0x0e80 && cp <= 0x0eff) counts.LO = (counts.LO ?? 0) + 1;
    else if (cp >= 0x1000 && cp <= 0x109f) counts.MY = (counts.MY ?? 0) + 1;
    else if (cp >= 0x1780 && cp <= 0x17ff) counts.KM = (counts.KM ?? 0) + 1;
    else if ((cp >= 0x0370 && cp <= 0x03ff) || (cp >= 0x1f00 && cp <= 0x1fff)) counts.GR = (counts.GR ?? 0) + 1;
    else if (cp >= 0xac00 && cp <= 0xd7af) counts.KO = (counts.KO ?? 0) + 1;
    else if (cp >= 0x0590 && cp <= 0x05ff) counts.HE = (counts.HE ?? 0) + 1;
    else if (cp >= 0x0530 && cp <= 0x058f) counts.HY = (counts.HY ?? 0) + 1;
    else if (cp >= 0x10a0 && cp <= 0x10ff) counts.KA = (counts.KA ?? 0) + 1;
    else if (cp >= 0x0900 && cp <= 0x097f) counts.HI = (counts.HI ?? 0) + 1;
    else if (cp >= 0x3040 && cp <= 0x30ff) counts.JA = (counts.JA ?? 0) + 1;
    else if (cp >= 0x0980 && cp <= 0x09ff) counts.BN = (counts.BN ?? 0) + 1;
    else if (cp >= 0x0b80 && cp <= 0x0bff) counts.TA = (counts.TA ?? 0) + 1;
    else if (cp >= 0x0a00 && cp <= 0x0a7f) counts.PA = (counts.PA ?? 0) + 1;
    else if (cp >= 0x0c00 && cp <= 0x0c7f) counts.TE = (counts.TE ?? 0) + 1;
    else if (cp >= 0x1200 && cp <= 0x137f) counts.AM = (counts.AM ?? 0) + 1;
    else if (cp >= 0x0600 && cp <= 0x06ff) counts.AR = (counts.AR ?? 0) + 1;
  }
  let bestLang = "";
  let bestCnt = 0;
  for (const [k, cnt] of Object.entries(counts)) {
    if (cnt > bestCnt) {
      bestCnt = cnt;
      bestLang = k;
    }
  }
  if (bestCnt >= 3) return bestLang;

  // Cyrillic disambiguation (check Ukrainian & Serbian unique letters before Russian)
  if ((sampleText.match(/[іїєґІЇЄҐ]/g)?.length ?? 0) >= 2) return "UK";
  if ((sampleText.match(/[ђјљњћџЂЈЉЊЋЏ]/g)?.length ?? 0) >= 2) return "SR";
  if ((sampleText.match(/[А-Яа-яЁё]/g)?.length ?? 0) >= 8) return "RU";

  // Latin-script disambiguation: Vietnamese diacritics & Hmong lexical markers
  if (
    (sampleText.match(
      /[ăâđêôơưĂÂĐÊÔƠƯảẩẳẻểỉỏổởủửỷấầẫậắằẵặếềễệốồỗộớờỡợứừữự]/g,
    )?.length ?? 0) >= 4
  ) {
    return "VI";
  }
  if (
    (sampleText.match(
      /\b(?:vajtswv|ntseeg|muaj|hwj|chim|nkaus|txoj|ntsiab|tshaj|nyob|thiab|lawv|kuv)\b/gi,
    )?.length ?? 0) >= 4
  ) {
    return "HMN";
  }

  return "";
}

export function buildKeywordsList(name: string, rawKeywords: string): string[] {
  const parts = (rawKeywords || "")
    .split(/[,，、;；]+/)
    .map((x) => x.trim())
    .filter(Boolean);
  const cleanName = name.trim();
  if (cleanName && !parts.includes(cleanName)) {
    parts.unshift(cleanName);
  }
  if (!rawKeywords.trim() && cleanName.endsWith("语") && cleanName.length >= 2) {
    const short = cleanName.slice(0, -1);
    const cand = short.length <= 2 ? `中英${short}` : `中英${short[0]}`;
    if (!parts.includes(cand)) parts.push(cand);
  }
  return parts;
}

export function recordRecentPartLang(code: string, recentCodes: string[] = [], maxItems = 6): string[] {
  const norm = (code || "").replace(/[^A-Za-z0-9_-]/g, "").toUpperCase();
  const existing = recentCodes
    .map((c) => (c || "").replace(/[^A-Za-z0-9_-]/g, "").toUpperCase())
    .filter((c) => c && c !== "AUTO" && c !== "XX");
  const deduped = [...new Set(existing)];
  if (!norm || norm === "AUTO" || norm === "XX") {
    return deduped.slice(0, maxItems);
  }
  return [norm, ...deduped.filter((c) => c !== norm)].slice(0, maxItems);
}

export function getPrioritizedPartLangOptions(
  entries: PartMergeLangEntry[],
  recentCodes: string[] = [],
): Array<{ value: string; label: string }> {
  const options: Array<{ value: string; label: string }> = [
    { value: "AUTO", label: AUTO_PART_LANG_LABEL },
  ];
  const byCode = new Map<string, PartMergeLangEntry>();
  for (const e of entries) {
    byCode.set(e.code.toUpperCase(), e);
  }
  const seen = new Set<string>();

  for (const e of entries) {
    const c = e.code.toUpperCase();
    if (e.favorite && !seen.has(c)) {
      options.push({ value: c, label: `★ ${c} - ${e.name}` });
      seen.add(c);
    }
  }

  for (const rawRc of recentCodes) {
    let rc = (rawRc || "").toUpperCase();
    if (!byCode.has(rc) && CODE_ALIASES[rc] && byCode.has(CODE_ALIASES[rc])) {
      rc = CODE_ALIASES[rc];
    }
    const entry = byCode.get(rc);
    if (entry && !seen.has(rc)) {
      options.push({ value: rc, label: `⏱ ${rc} - ${entry.name}` });
      seen.add(rc);
    }
  }

  for (const e of entries) {
    const c = e.code.toUpperCase();
    if (!seen.has(c)) {
      options.push({ value: c, label: `${c} - ${e.name}` });
      seen.add(c);
    }
  }
  return options;
}

// ---------------- Part Number, Noise Cleaning & Natural Outline Sorting ----------------

const TITLE_PART_WORD_RE = /[\s\-—–_]*(?:[Pp]art|[Pp]t\.?)\s*0*(\d{1,3})\s*$/;
const FILE_PART_WORD_RE =
  /(?:(?:[Pp]art|[Pp]t\.?)\s*0*(\d{1,3})|第\s*0*(\d{1,3})\s*(?:部分|分篇)|分篇\s*0*(\d{1,3}))(?!\d)/g;
const WORD_COUNT_PAREN_RE =
  /[\s_]*\((?:\d+(?:st|nd|rd|th)\s+)?(?:UP|RV|PR|TD|\d[\d,]*\s*words)[^)]*\)/gi;
const LEADING_BATCH_NOISE_RE =
  /^(?:[[(（][^\]）)]*[\])）]\s*)*(?:(?:审核)?定稿\s+|净稿\s+|初稿\s+|Final\s+|Clean(?:ed)?\s+|\(\s*clean\s*\)\s*|\d+\s*(?:\(\s*clean\s*\)\s*)?)+(?=[A-Z]{2,4}[_\-\s]+|中英)/i;
const ROMAN_TOKEN_RE = /^M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$/;
const ROMAN_VALS: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
const EN_NUMBER_WORDS: Record<string, number> = {
  one: 1, two: 2, three: 3, four: 4, five: 5,
  six: 6, seven: 7, eight: 8, nine: 9, ten: 10,
  eleven: 11, twelve: 12, thirteen: 13, fourteen: 14, fifteen: 15,
  sixteen: 16, seventeen: 17, eighteen: 18, nineteen: 19, twenty: 20,
  thirty: 30, forty: 40, fifty: 50,
  first: 1, second: 2, third: 3, fourth: 4, fifth: 5,
  sixth: 6, seventh: 7, eighth: 8, ninth: 9, tenth: 10,
};
const CN_DIGITS: Record<string, number> = {
  零: 0, 〇: 0, 一: 1, 二: 2, 两: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9,
};

function trimDashes(s: string): string {
  return (s || "").replace(/^[\s_\-—–]+|[\s_\-—–]+$/g, "");
}

function getFileStem(fileNameOrPath: string): string {
  const base = (fileNameOrPath || "").split(/[/\\]/).pop() ?? fileNameOrPath;
  return base.toLowerCase().endsWith(".docx") ? base.slice(0, -5) : base;
}

export function sanitizePartFilenameSegment(s: string, fallback = "整理稿"): string {
  const cleaned = (s || "")
    .replace(/[<>:"/\\|?*\x00-\x1f]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/\.+$/g, "");
  return cleaned || fallback;
}

function romanToInt(tok: string): number | null {
  const s = (tok || "").trim();
  if (!s || !ROMAN_TOKEN_RE.test(s)) return null;
  let total = 0;
  let prev = 0;
  for (let i = s.length - 1; i >= 0; i -= 1) {
    const v = ROMAN_VALS[s[i]] ?? 0;
    if (v < prev) total -= v;
    else {
      total += v;
      prev = v;
    }
  }
  return total >= 1 && total <= 200 ? total : null;
}

function cnNumeralToInt(s: string): number | null {
  if (!s) return null;
  let total = 0;
  let cur = 0;
  for (const ch of s) {
    if (ch in CN_DIGITS) {
      cur = CN_DIGITS[ch];
    } else if (ch === "十") {
      total += (cur > 0 ? cur : 1) * 10;
      cur = 0;
    } else if (ch === "百") {
      total += (cur > 0 ? cur : 1) * 100;
      cur = 0;
    } else {
      return null;
    }
  }
  total += cur;
  return total > 0 ? total : null;
}

export function stripFilenameTrailingNoise(stem: string): string {
  let s = (stem || "").replace(/\s+/g, " ").trim();
  s = s.replace(WORD_COUNT_PAREN_RE, "").trim();
  while (s) {
    const prev = s;
    s = s.replace(/[\s\-—–_]*(?:三语稿|外文单语稿)(?:[\s\-—–_]*20\d{6})?\s*$/, "").trim();
    s = s
      .replace(
        /[\s\-—–_]*(?:[Cc]lean(?:ed)?(?:\s+[Ff]ile|[\-_\s]+[A-Za-z0-9]{1,4})?|[Ff]inal|(?:审核)?定稿|净稿|-\s*[Cc]opy)\s*$/,
        "",
      )
      .trim();
    s = s.replace(WORD_COUNT_PAREN_RE, "").trim();
    s = s
      .replace(
        /[\s\-—–_]*20\d{6}(?:[\s\-_]*[Cc]lean(?:ed)?(?:[\-_\s]+[A-Za-z0-9]{1,4})?)?\s*(?:片段)?\s*$/,
        "",
      )
      .trim();
    s = s.replace(/[\s\-—–_]*片段\s*$/, "").trim();
    s = trimDashes(s);
    if (s === prev) break;
  }
  return trimDashes(s);
}

export function cleanPartTitleNoise(raw: string, isFilenameStem = false): string {
  let s = stripFilenameTrailingNoise(raw || "");
  if (!s) return "";
  if (isFilenameStem) {
    s = s.replace(LEADING_BATCH_NOISE_RE, "").trim();
    s = s.replace(/^中英[^\s_-]{1,4}[_\-\s]+/, "").trim();
    s = s.replace(/^\d+\s+(?=[A-Z]{2,3}[_-])/, "").trim();
    s = s.replace(/^[A-Z]{2,3}[_-]+/, "").trim();
    s = s.replace(/^\d{1,3}[_-]+(?=[\u4e00-\u9fff《])/, "").trim();
  }
  return trimDashes(s);
}

export function splitStemSectionAndPart(filenameOrStem: string): {
  section: string;
  partNum: number | null;
} {
  const rawStem = getFileStem(filenameOrStem);
  let s = stripFilenameTrailingNoise(rawStem);
  s = s.replace(LEADING_BATCH_NOISE_RE, "").trim();

  let bestMatch: RegExpExecArray | null = null;
  FILE_PART_WORD_RE.lastIndex = 0;
  let cand: RegExpExecArray | null;
  while ((cand = FILE_PART_WORD_RE.exec(s)) !== null) {
    const before = s.slice(0, cand.index);
    const after = s.slice(cand.index + cand[0].length);
    if (before.endsWith("(") && after.startsWith(")") && trimDashes(after.replace(/^\)+/, "")).length >= 4) {
      continue;
    }
    if (trimDashes(after).length >= 16 && /[A-Za-z\u4e00-\u9fff]{4,}/.test(after)) {
      continue;
    }
    bestMatch = cand;
  }
  if (bestMatch) {
    const numStr = bestMatch[1] ?? bestMatch[2] ?? bestMatch[3] ?? "0";
    const partNum = Number.parseInt(numStr, 10);
    const left = s.slice(0, bestMatch.index).replace(/[\s_\-—–(]+$/g, "");
    const right = s.slice(bestMatch.index + bestMatch[0].length).replace(/^[)\s_\-—–]+/g, "");
    return {
      section: trimDashes(`${left} ${right}`),
      partNum,
    };
  }

  const datePartM = /^(.*?日)[\s\-—–_]*0*(\d{1,2})\s*$/.exec(s);
  if (datePartM) {
    return {
      section: trimDashes(datePartM[1]),
      partNum: Number.parseInt(datePartM[2], 10),
    };
  }

  const endM = /^(.*?)(?:\s*[\-—–_]\s*0*(\d{1,2}))\s*$/.exec(s);
  if (endM) {
    const prefix = endM[1].trim();
    if (
      prefix.length >= 4 &&
      !/^[A-Za-z]{2,4}$/.test(prefix) &&
      !/(?:19|20)\d{2}$/.test(prefix) &&
      !/选段\s*\d+$/.test(prefix)
    ) {
      return {
        section: trimDashes(prefix),
        partNum: Number.parseInt(endM[2], 10),
      };
    }
  }

  return { section: s, partNum: null };
}

export function extractPartNumFromFilename(filename: string): number | null {
  return splitStemSectionAndPart(filename).partNum;
}

export function parseTitleAndPart(
  rawTitle: string,
  fallbackFilename = "",
): { baseTitle: string; partNum: number | null } {
  const t = cleanPartTitleNoise(rawTitle, false);
  const m1 = TITLE_PART_WORD_RE.exec(t);
  if (m1) {
    return {
      baseTitle: cleanPartTitleNoise(t.slice(0, m1.index), false),
      partNum: Number.parseInt(m1[1], 10),
    };
  }
  const m2 = /(.*?)(?:\s*[\-—–_]\s*0*(\d{1,2}))\s*$/.exec(t);
  if (m2) {
    const prefix = m2[1].trim();
    if (
      prefix.length >= 4 &&
      !/^[A-Za-z]{2,4}$/.test(prefix) &&
      !/20\d{2}[\-—–_]\d{1,2}$/.test(prefix)
    ) {
      return {
        baseTitle: cleanPartTitleNoise(prefix, false),
        partNum: Number.parseInt(m2[2], 10),
      };
    }
  }
  const fnPart = fallbackFilename ? extractPartNumFromFilename(fallbackFilename) : null;
  return { baseTitle: t, partNum: fnPart };
}

type SortToken = [0, number] | [1, string];

function tokenizeSectionForNaturalSort(sectionStr: string): SortToken[] {
  const tokens: SortToken[] = [];
  const rawParts =
    (sectionStr || "").match(
      /\d+|[零〇一二两三四五六七八九十百]+|[A-Za-z]+(?:\.[A-Za-z]+)*\.?|[\u4e00-\u9fff]/g,
    ) ?? [];
  const n = rawParts.length;
  let i = 0;
  while (i < n) {
    const tok = rawParts[i];
    if (/^\d+$/.test(tok)) {
      tokens.push([0, Number.parseInt(tok, 10)]);
      i += 1;
      continue;
    }
    const cnVal = cnNumeralToInt(tok);
    if (cnVal !== null) {
      tokens.push([0, cnVal]);
      i += 1;
      continue;
    }
    const hasDot = tok.endsWith(".");
    const bare = hasDot ? tok.slice(0, -1) : tok;
    const prevIsNum = tokens.length > 0 && tokens[tokens.length - 1][0] === 0;
    if (
      bare &&
      bare === bare.toUpperCase() &&
      /^[A-Z]+$/.test(bare) &&
      (hasDot || bare.length >= 2) &&
      !["C", "D", "L", "M"].includes(bare)
    ) {
      if (!(bare.length === 1 && prevIsNum)) {
        const prevWord =
          tokens.length > 0 && tokens[tokens.length - 1][0] === 1
            ? String(tokens[tokens.length - 1][1])
            : "";
        if (
          hasDot ||
          [
            "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI",
            "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX",
          ].includes(bare) ||
          ["part", "section", "item", "chapter", "vol", "volume"].includes(prevWord)
        ) {
          const rVal = romanToInt(bare);
          if (rVal !== null && rVal <= 50) {
            tokens.push([0, rVal]);
            i += 1;
            continue;
          }
        }
      }
    }

    const low = bare.toLowerCase();
    if (low in EN_NUMBER_WORDS) {
      let val = EN_NUMBER_WORDS[low];
      if ([20, 30, 40, 50].includes(val) && i + 1 < n) {
        const nxtLow = rawParts[i + 1].replace(/\.+$/, "").toLowerCase();
        if (nxtLow in EN_NUMBER_WORDS && EN_NUMBER_WORDS[nxtLow] >= 1 && EN_NUMBER_WORDS[nxtLow] <= 9) {
          val += EN_NUMBER_WORDS[nxtLow];
          i += 1;
        }
      }
      tokens.push([0, val]);
      i += 1;
      continue;
    }

    tokens.push([1, low]);
    i += 1;
  }
  return tokens;
}

function compareSortTokens(a: SortToken[], b: SortToken[]): number {
  const len = Math.min(a.length, b.length);
  for (let i = 0; i < len; i += 1) {
    const ta = a[i];
    const tb = b[i];
    if (ta[0] !== tb[0]) return ta[0] - tb[0];
    if (ta[0] === 0 && tb[0] === 0) {
      if (ta[1] !== tb[1]) return ta[1] - tb[1];
    } else if (ta[0] === 1 && tb[0] === 1) {
      if (ta[1] !== tb[1]) return ta[1] < tb[1] ? -1 : 1;
    }
  }
  return a.length - b.length;
}

export function naturalSortPartItems<T>(
  items: T[],
  getFileName: (item: T) => string,
): T[] {
  return [...items].sort((a, b) => {
    const nameA = getFileName(a);
    const nameB = getFileName(b);
    const spA = splitStemSectionAndPart(nameA);
    const spB = splitStemSectionAndPart(nameB);
    const tokCmp = compareSortTokens(
      tokenizeSectionForNaturalSort(spA.section),
      tokenizeSectionForNaturalSort(spB.section),
    );
    if (tokCmp !== 0) return tokCmp;
    const hasPartA = spA.partNum === null ? 0 : 1;
    const hasPartB = spB.partNum === null ? 0 : 1;
    if (hasPartA !== hasPartB) return hasPartA - hasPartB;
    const pnA = spA.partNum ?? 0;
    const pnB = spB.partNum ?? 0;
    if (pnA !== pnB) return pnA - pnB;
    return nameA.toLowerCase().localeCompare(nameB.toLowerCase());
  });
}

export function extractArticleGroupKey(
  parentDirKey: string,
  fileName: string,
  baseTitle = "",
): string {
  const normParent = (parentDirKey || "").replace(/\\/g, "/").replace(/\/+$/, "").toLowerCase();
  const { section } = splitStemSectionAndPart(fileName);
  let rootS = section.replace(/^(?:中英[^\s_-]{1,4}|[A-Za-z]{2,4})[_\-\s]+/, "").trim();
  rootS = rootS.replace(/[\s\-—–_]*三语稿[\s\-—–_]*$/, "").trim();
  const outlineM = /^(.{4,}?)[_\-—–]+\s*(?:[IVX]+\.|[A-Z]\.|[（(]\d+[)）]|\d+[．.、])\s*.+$/.exec(rootS);
  if (outlineM) {
    rootS = outlineM[1].trim();
  }
  let normRoot = rootS.replace(/[\s_\-—–《》“”"']+/g, "").toLowerCase();
  if (!normRoot && baseTitle) {
    normRoot = baseTitle.replace(/[\s_\-—–《》“”"']+/g, "").toLowerCase();
  }
  return `${normParent}::${normRoot || getFileStem(fileName).toLowerCase()}`;
}

export function isAlreadyMergedTrilingualOrMonoOutput(fileName: string): boolean {
  const stem = getFileStem(fileName);
  if (stem.includes("外文单语稿")) return true;
  if (/[\s\-—–_]三语稿(?:[\s\-—–_]*20\d{6})?$/.test(stem)) {
    return extractPartNumFromFilename(fileName) === null;
  }
  return false;
}

export function buildFellowshipOutputName(
  triPrefix: string,
  baseTitle: string,
  dateYmd: string,
  partNum: number | null = null,
): string {
  const pfx = sanitizePartFilenameSegment(triPrefix, "中英外").replace(/_+$/, "");
  const strippedBase = parseTitleAndPart(baseTitle).baseTitle || cleanPartTitleNoise(baseTitle, false) || baseTitle;
  const cleanTitle = sanitizePartFilenameSegment(strippedBase, "合并定稿");
  const dt = (dateYmd || "").replace(/\D/g, "") || new Date().toISOString().slice(0, 10).replace(/-/g, "");
  if (partNum !== null) {
    return `${pfx}_${cleanTitle}-${String(partNum).padStart(2, "0")}-三语稿-${dt}.docx`;
  }
  return `${pfx}_${cleanTitle}-三语稿-${dt}.docx`;
}

export function buildMonolingualOutputName(
  langCode: string,
  baseTitle: string,
  dateYmd: string,
  partNum: number | null = null,
): string {
  const code = sanitizePartFilenameSegment((langCode || "XX").trim().toUpperCase(), "XX").replace(/_+$/, "") || "XX";
  const strippedBase = parseTitleAndPart(baseTitle).baseTitle || cleanPartTitleNoise(baseTitle, false) || baseTitle;
  const cleanTitle = sanitizePartFilenameSegment(strippedBase, "合并定稿");
  const dt = (dateYmd || "").replace(/\D/g, "") || new Date().toISOString().slice(0, 10).replace(/-/g, "");
  if (partNum !== null) {
    return `${code}_${cleanTitle}-${String(partNum).padStart(2, "0")}-外文单语稿-${dt}.docx`;
  }
  return `${code}_${cleanTitle}-外文单语稿-${dt}.docx`;
}
