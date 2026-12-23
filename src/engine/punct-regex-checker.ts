import type { DocxRun } from "../docx/docx-model";
import type { PunctuationRule } from "../types/domain";

export interface PunctRegexRuleSpec {
  ruleId: string;
  name: string;
  pattern: string;
  description: string;
  caseSensitive?: boolean;
  maskPatterns?: string[];
  severity?: "warn" | "info";
}

export interface PunctRegexIssue {
  ruleId: string;
  ruleName: string;
  matchedText: string;
  contextSnippet: string;
  description: string;
}

const SPECIAL_NBSP_RE = /[\u00A0\u202F\u2007\u2009\u200A\u2002-\u2006\u2008\u205F]/g;
const ZERO_WIDTH_JUNK_RE = /[\u200B\uFEFF\u2060\u00AD]/g;
const BIDI_MARKS_RE = /[\u200E\u200F]/g;
const RTL_SCRIPT_RE = /[\u0590-\u06FF\u0750-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;

const CONNECTED_ELLIPSIS_LANGS = new Set([
  "fr", "ht", "sk", "cs", "pl", "uk", "bg", "sr", "hr", "sl", "ro",
  "de", "pt", "es", "it", "nl", "el", "gr", "ne", "th", "vi", "tl",
  "hmn", "sw", "ko", "mn", "hy", "en",
]);

const THREE_DOT_ELLIPSIS_LANGS = new Set([
  "ru", "hu", "hi", "mr", "my", "km", "lo", "id", "ms", "ar", "fa", "ur", "he",
]);

const STRAIGHT_QUOTE_NATIVE_LANGS = new Set(["ar", "fa", "ur", "he"]);

function normCode(langCode: string): string {
  const c = (langCode || "").trim().toLowerCase();
  if (c === "el") return "gr";
  if (c === "ua") return "uk";
  if (c === "kr") return "ko";
  if (c === "in") return "id";
  if (c === "fil" || c === "fp") return "tl";
  if (c === "hm") return "hmn";
  if (c === "po") return "pl";
  if (c === "iw") return "he";
  return c;
}

function isRtlContext(code: string, text: string): boolean {
  return STRAIGHT_QUOTE_NATIVE_LANGS.has(code) || RTL_SCRIPT_RE.test(text);
}

/**
 * Normalize NBSP / thin spaces -> ASCII ' ' (preserving U+3000 CJK full-width space)
 * and strip zero-width boxes / soft-hyphens (preserving U+200C/U+200D ZWJ/ZWNJ).
 */
export function normalizeSpecialSpacesAndJunk(text: string, langCode: string): { text: string; fixed: number } {
  if (!text) return { text: "", fixed: 0 };
  const code = normCode(langCode);
  let fixed = 0;
  let out = text.replace(SPECIAL_NBSP_RE, () => {
    fixed += 1;
    return " ";
  });
  out = out.replace(ZERO_WIDTH_JUNK_RE, () => {
    fixed += 1;
    return "";
  });
  if (!isRtlContext(code, out)) {
    out = out.replace(BIDI_MARKS_RE, () => {
      fixed += 1;
      return "";
    });
  }
  return { text: out, fixed };
}

/**
 * Deterministically convert paired straight ASCII double quotes `"..."` into the target
 * language's typographic quotes (`rule.doubleOpen` / `rule.doubleClose`, or nested `singleOpen`/`singleClose`
 * when already inside outer double quotes), and insert missing space after `:` or Thai `ว่า` before an opening quote.
 */
function convertPairedStraightQuotesInString(
  text: string,
  rule: PunctuationRule,
): { text: string; fixed: number } {
  const code = normCode(rule.langCode);
  if (!text.includes('"') || STRAIGHT_QUOTE_NATIVE_LANGS.has(code)) {
    return { text, fixed: 0 };
  }
  const quoteCount = [...text].filter((c) => c === '"').length;
  if (quoteCount < 2 || quoteCount % 2 !== 0) {
    return { text, fixed: 0 };
  }

  const dOpen = rule.doubleOpen || "“";
  const dClose = rule.doubleClose || "”";
  const sOpen = rule.singleOpen || dOpen;
  const sClose = rule.singleClose || dClose;
  const distinctOuter = dOpen.trim() !== dClose.trim();

  let outerDepth = 0;
  let straightOpen = false;
  let fixed = 0;
  let out = "";

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (distinctOuter && ch === dOpen.trim()) {
      outerDepth += 1;
      out += ch;
      continue;
    }
    if (distinctOuter && ch === dClose.trim() && outerDepth > 0) {
      outerDepth -= 1;
      out += ch;
      continue;
    }
    if (ch === '"') {
      fixed += 1;
      const useNested = outerDepth > 0 && !rule.preserveInnerQuotes;
      if (!straightOpen) {
        const openTok = useNested ? sOpen : dOpen;
        const prevCh = out.length > 0 ? out[out.length - 1] : "";
        const needsSpaceBefore =
          (prevCh === ":" && !/^(?:zh|ja|ko)$/i.test(code)) ||
          (code === "th" && /[\u0E00-\u0E7F]$/.test(out));
        out += `${needsSpaceBefore ? " " : ""}${openTok}`;
        straightOpen = true;
      } else {
        const closeTok = useNested ? sClose : dClose;
        out += closeTok;
        straightOpen = false;
      }
      continue;
    }
    out += ch;
  }

  return { text: out, fixed };
}

/**
 * Apply deterministic, safe punctuation-manual regex cleanups for the target language.
 * Runs directly during article conversion / update ("转文章的同时也过下正则").
 */
export function applyLanguagePunctuationRegexCleanups(
  rawText: string,
  rule: PunctuationRule,
): { text: string; fixedCount: number } {
  if (!rawText) return { text: "", fixedCount: 0 };
  const code = normCode(rule.langCode);
  let fixedCount = 0;

  const sp = normalizeSpecialSpacesAndJunk(rawText, code);
  let s = sp.text;
  fixedCount += sp.fixed;

  const applyRe = (re: RegExp, repl: string | ((...args: string[]) => string)) => {
    const next = typeof repl === "string" ? s.replace(re, repl) : s.replace(re, repl as never);
    if (next !== s) {
      fixedCount += 1;
      s = next;
    }
  };

  // 1. Strip tabs -> space and trim per-line leading/trailing spaces
  applyRe(/\t+/g, " ");
  applyRe(/^[ ]+|[ ]+$/gm, "");

  // 2. Intra-word straight apostrophe -> curly ’ when rule.apostrophe === "’"
  if (!STRAIGHT_QUOTE_NATIVE_LANGS.has(code) && (rule.apostrophe === "’" || !rule.apostrophe)) {
    applyRe(/([\p{L}\p{M}\p{N}])'([\p{L}\p{M}\p{N}])/gu, "$1’$2");
    if (code === "nl") {
      applyRe(/(^|[\s(“‘(])'([stST]\b)/g, "$1’$2");
    }
  }

  // 3. Paired straight ASCII double quotes "..." -> language typographic quotes
  const sq = convertPairedStraightQuotesInString(s, rule);
  s = sq.text;
  fixedCount += sq.fixed;

  // 4. Language-specific deterministic replacements from official 34-language manuals
  if (code === "ro") {
    // RO_OLD_CEDILLA: ş/ţ -> ș/ț
    const roMap: Record<string, string> = { "ş": "ș", "ţ": "ț", "Ş": "Ș", "Ţ": "Ț" };
    applyRe(/[şţŞŢ]/g, (m) => roMap[m] ?? m);
  } else if (code === "ne") {
    // NE_UNNORMALIZED_PARAMESHWAR
    applyRe(/परमेश्वर/g, "परमेश्‍वर");
  } else if (code === "fr" || code === "ht") {
    applyRe(/\bTout\s+Puissant\b/g, "Tout-Puissant");
    applyRe(/«(?![\s»])/g, "« ");
    applyRe(/(?<![\s«(\[?!…])([;!?»])/g, " $1");
    applyRe(/ ([,)]|\.(?!\.))/g, "$1");
    applyRe(/(\d+) +:\s*(\d+)|(\d+):\s+(\d+)/g, (_m, a, b, c, d) => (a ? `${a}:${b}` : `${c}:${d}`));
  } else if (code === "gr") {
    // Greek question mark ; instead of English ?
    applyRe(/([\u0370-\u03FF\u1F00-\u1FFF])\?/g, "$1;");
    // GR_EXTRA_DOT_AFTER_QUOTE: !». or ;». -> !» / ;»
    applyRe(/([;!])([»”])\.(?!\.)/g, "$1$2");
  } else if (code === "hy") {
    // HY_ASCII_COLON_AS_PERIOD: Armenian word followed by ASCII : at sentence/clause end -> Armenian ։ (U+0589)
    applyRe(/([\u0531-\u0587]):(?=\s|$|[»)])/g, "$1։");
    applyRe(/։{2,}/g, "։");
  }

  // 5. Ellipsis normalization (preserving 12-dot standalone lines, (...), [...], and Vietnamese v.v...)
  if (!/^\.{6,}$/.test(s.trim())) {
    if (CONNECTED_ELLIPSIS_LANGS.has(code)) {
      if (code === "vi") {
        applyRe(/(?<!\.|\(|\[|v\.v)\.{3}(?!\.|\)|\])/gi, "…");
      } else {
        applyRe(/(?<!\.|\(|\[)\.{3}(?!\.|\)|\])/g, "…");
      }
    } else if (THREE_DOT_ELLIPSIS_LANGS.has(code)) {
      applyRe(/(?<!\(|\[)…(?!\)|\])/g, "...");
    }
  }

  // 6. Bible chapter:verse colon space cleanup (e.g. "Juan 10: 27" -> "Juan 10:27", except Arabic)
  if (code !== "ar") {
    applyRe(/(\p{L}\s+\d{1,3}):[ ]+(\d{1,3})/gu, "$1:$2");
  }

  // 7. Language-aware whitespace & punctuation spacing cleanup
  if (code === "th") {
    applyRe(/ {3,}/g, "  ");
    applyRe(/[ ]+([:?!)”’—ๆ])/g, "$1");
    applyRe(/([(“‘—])[ ]+/g, "$1");
  } else if (code === "fr" || code === "ht") {
    applyRe(/ {2,}/g, " ");
    applyRe(/([(“‘])[ ]+/g, "$1");
    // French typography: space before ':' after letters/closing quotes (never touching URLs like https:// or 16:26)
    applyRe(/([\p{L}»”)']):(?!\/\/|\d)/gu, "$1 :");
    applyRe(/ :([^\s])/g, " : $1");
  } else if (code === "hi" || code === "ne" || code === "mr") {
    applyRe(/ {2,}/g, " ");
    applyRe(/[ ]+([,;!?।॥)”’])/g, "$1");
    applyRe(/([(“‘])[ ]+/g, "$1");
  } else if (code === "km") {
    applyRe(/ {2,}/g, " ");
    applyRe(/[ ]+([,;:?!៖)»]|។(?!ល។)|\.(?!\.))/g, "$1");
    applyRe(/([(«])[ ]+/g, "$1");
  } else if (code === "ja") {
    applyRe(/ {2,}/g, " ");
    applyRe(/[ ]+([、。，．：；？！）』」])/g, "$1");
  } else if (code === "id" || code === "ms") {
    applyRe(/ {2,}/g, " ");
    applyRe(/[ ]+([,;:?!)”’—])/g, "$1");
    applyRe(/([(“‘—])[ ]+/g, "$1");
  } else {
    applyRe(/ {2,}/g, " ");
    if (code === "nl") {
      // Protect Dutch ’s / ’t before stripping space before closing quote
      applyRe(/[ ]+([,;:?!)%]|\.(?!\.))/g, "$1");
      applyRe(/[ ]+(”)/g, "$1");
    } else {
      const cq = rule.doubleClose.trim();
      applyRe(/[ ]+([,;:!?)]|\.(?!\.))/g, "$1");
      if (cq && cq !== "»") {
        const escCq = cq.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        applyRe(new RegExp(`[ ]+(${escCq})`, "g"), "$1");
      } else if (cq === "»") {
        applyRe(/[ ]+(»)/g, "$1");
      }
    }
    const oq = rule.doubleOpen.trim();
    if (oq && rule.doubleOpen === oq) {
      const escOq = oq.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      applyRe(new RegExp(`([(${escOq}])[ ]+`, "g"), "$1");
    } else {
      applyRe(/\([ ]+/g, "(");
    }
  }

  // 8. Ensure space between ':' and opening quote in Western/Latin/Cyrillic/Greek scripts (`:«` or `:“` -> `: «` / `: “`)
  if (!/^(?:zh|ja|ko|th|km|lo|my)$/i.test(code)) {
    const oq = rule.doubleOpen.trim();
    if (oq) {
      const escOq = oq.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      applyRe(new RegExp(`:(?=${escOq})`, "g"), ": ");
    }
  }

  return { text: s, fixedCount };
}

/**
 * Apply deterministic regex cleanups across `DocxRun[]` while preserving blue/bold/font-size run boundaries.
 */
export function applyLanguagePunctuationRegexCleanupsToRuns(
  runs: DocxRun[],
  rule: PunctuationRule,
): { runs: DocxRun[]; fixedCount: number } {
  if (!runs || runs.length === 0) return { runs: [], fixedCount: 0 };
  const code = normCode(rule.langCode);
  const cloned = runs.map((r) => ({ ...r }));
  let fixedCount = 0;

  // 1. Normalize NBSP/zero-width junk, intra-word apostrophes, and single-run deterministic replacements
  const totalStraightQuotes = cloned.reduce(
    (sum, r) => sum + [...(r.text || "")].filter((c) => c === '"').length,
    0,
  );
  const canPairStraightQuotes =
    !STRAIGHT_QUOTE_NATIVE_LANGS.has(code) &&
    totalStraightQuotes >= 2 &&
    totalStraightQuotes % 2 === 0;

  const dOpen = rule.doubleOpen || "“";
  const dClose = rule.doubleClose || "”";
  const sOpen = rule.singleOpen || dOpen;
  const sClose = rule.singleClose || dClose;
  const distinctOuter = dOpen.trim() !== dClose.trim();
  let outerDepth = 0;
  let straightOpen = false;

  for (let idx = 0; idx < cloned.length; idx += 1) {
    const run = cloned[idx];
    let t = run.text || "";
    const sp = normalizeSpecialSpacesAndJunk(t, code);
    t = sp.text;
    fixedCount += sp.fixed;

    t = t.replace(/\t+/g, " ");
    if (!STRAIGHT_QUOTE_NATIVE_LANGS.has(code) && (rule.apostrophe === "’" || !rule.apostrophe)) {
      const nextApo = t.replace(/([\p{L}\p{M}\p{N}])'([\p{L}\p{M}\p{N}])/gu, "$1’$2");
      if (nextApo !== t) {
        fixedCount += 1;
        t = nextApo;
      }
    }

    if (canPairStraightQuotes && (t.includes('"') || distinctOuter)) {
      let buf = "";
      const prevRunTail = idx > 0 ? cloned[idx - 1].text.slice(-1) : "";
      for (let ci = 0; ci < t.length; ci += 1) {
        const ch = t[ci];
        if (distinctOuter && ch === dOpen.trim()) {
          outerDepth += 1;
          buf += ch;
          continue;
        }
        if (distinctOuter && ch === dClose.trim() && outerDepth > 0) {
          outerDepth -= 1;
          buf += ch;
          continue;
        }
        if (ch === '"') {
          fixedCount += 1;
          const useNested = outerDepth > 0 && !rule.preserveInnerQuotes;
          if (!straightOpen) {
            const openTok = useNested ? sOpen : dOpen;
            const prevCh = buf.length > 0 ? buf[buf.length - 1] : prevRunTail;
            const needsSpace =
              (prevCh === ":" && !/^(?:zh|ja|ko)$/i.test(code)) ||
              (code === "th" && /[\u0E00-\u0E7F]/.test(prevCh));
            buf += `${needsSpace ? " " : ""}${openTok}`;
            straightOpen = true;
          } else {
            buf += useNested ? sClose : dClose;
            straightOpen = false;
          }
          continue;
        }
        buf += ch;
      }
      t = buf;
    }

    if (code === "ro") {
      const roMap: Record<string, string> = { "ş": "ș", "ţ": "ț", "Ş": "Ș", "Ţ": "Ț" };
      const nextRo = t.replace(/[şţŞŢ]/g, (m) => roMap[m] ?? m);
      if (nextRo !== t) {
        fixedCount += 1;
        t = nextRo;
      }
    } else if (code === "ne") {
      const nextNe = t.replace(/परमेश्वर/g, "परमेश्‍वर");
      if (nextNe !== t) {
        fixedCount += 1;
        t = nextNe;
      }
    } else if (code === "fr" || code === "ht") {
      const nextFr = t.replace(/\bTout\s+Puissant\b/g, "Tout-Puissant");
      if (nextFr !== t) {
        fixedCount += 1;
        t = nextFr;
      }
    } else if (code === "gr") {
      const nextGr = t
        .replace(/([\u0370-\u03FF\u1F00-\u1FFF])\?/g, "$1;")
        .replace(/([;!])([»”])\.(?!\.)/g, "$1$2");
      if (nextGr !== t) {
        fixedCount += 1;
        t = nextGr;
      }
    } else if (code === "hy") {
      const nextHy = t.replace(/([\u0531-\u0587]):(?=\s|$|[»)])/g, "$1։").replace(/։{2,}/g, "։");
      if (nextHy !== t) {
        fixedCount += 1;
        t = nextHy;
      }
    }

    if (!/^\.{6,}$/.test(t.trim())) {
      if (CONNECTED_ELLIPSIS_LANGS.has(code)) {
        const nextEl =
          code === "vi"
            ? t.replace(/(?<!\.|\(|\[|v\.v)\.{3}(?!\.|\)|\])/gi, "…")
            : t.replace(/(?<!\.|\(|\[)\.{3}(?!\.|\)|\])/g, "…");
        if (nextEl !== t) {
          fixedCount += 1;
          t = nextEl;
        }
      } else if (THREE_DOT_ELLIPSIS_LANGS.has(code)) {
        const nextEl = t.replace(/(?<!\(|\[)…(?!\)|\])/g, "...");
        if (nextEl !== t) {
          fixedCount += 1;
          t = nextEl;
        }
      }
    }

    if (code !== "ar") {
      const nextCol = t.replace(/(\p{L}\s+\d{1,3}):[ ]+(\d{1,3})/gu, "$1:$2");
      if (nextCol !== t) {
        fixedCount += 1;
        t = nextCol;
      }
    }

    if (code === "th") {
      t = t.replace(/ {3,}/g, "  ");
    } else {
      t = t.replace(/ {2,}/g, " ");
    }

    run.text = t;
  }

  // Trim leading whitespace on first run and trailing whitespace on last run
  if (cloned.length > 0) {
    cloned[0].text = cloned[0].text.replace(/^[ ]+/, "");
    cloned[cloned.length - 1].text = cloned[cloned.length - 1].text.replace(/[ ]+$/, "");
  }

  return { runs: cloned, fixedCount };
}

// ---------------------------------------------------------------------------
// Built-in 34-Language Punctuation-Doc Regex Inspection Rules (Check-only items)
// ---------------------------------------------------------------------------

function mk(ruleId: string, name: string, pattern: string, description: string, maskPatterns?: string[]): PunctRegexRuleSpec {
  return { ruleId, name, pattern, description, caseSensitive: true, maskPatterns };
}

const BUILTIN_INSPECTION_RULES: Record<string, PunctRegexRuleSpec[]> = {
  fr: [
    mk("FR_WRONG_QUOTES", "残留竖直引号或德式引号", `["'„‟ʺ]`, "法语应使用 « »、“” 与弯撇号 ’"),
    mk("FR_WRONG_DASH", "误用长破折号", `[—─−‒]`, "法语破折号应使用 –（前后空 1 格）"),
  ],
  sk: [
    mk("SK_WRONG_QUOTES", "错误引号(应为 „ “ 与 ‚ ‘)", `[»«'"”’]`, "斯洛伐克语双引号应为 „ “、单引号为 ‚ ‘"),
    mk("SK_WRONG_DASH", "误用长破折号", `[─―−—]`, "斯洛伐克语破折号应使用 –（前后空格）"),
  ],
  pl: [
    mk("PL_WRONG_QUOTES", "错误引号(应为 „” 与 »«)", `["“'ˮ‟ʺ‘’]`, "波兰语双引号应为 „”、单引号为 »«"),
    mk("PL_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,][”«]`, "波兰语逗号、句号应放在引号外面"),
  ],
  ru: [
    mk("RU_WRONG_QUOTES", "错误引号(应为 «» 与 „“)", `["'‟”‘’]`, "俄语双引号应为 «»、单引号为 „“"),
    mk("RU_FOUR_DOTS", "四个及以上句点", `\\.{4,}`, "俄语省略号为 3 个点 ...，不应出现 4 个点", [`^\\.{6,}$`]),
  ],
  uk: [
    mk("UK_WRONG_QUOTES", "残留竖直引号", `[‟"']`, "乌克兰语双引号为 «»、内层引号为 “” / ‘’"),
    mk("UK_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,][»”]`, "乌克兰语逗号、句号应放在引号外面"),
  ],
  bg: [
    mk("BG_WRONG_QUOTES", "错误引号(保语应用 „“)", `[«»”'"]`, "保加利亚语统一使用 „“"),
    mk("BG_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,]“`, "保加利亚语逗号、句号应放在后引号 “ 外面"),
  ],
  hr: [
    mk("HR_WRONG_QUOTES", "错误引号(克罗地亚语双引号应为 „”)", `[«»“'"‟]`, "克罗地亚语双引号应使用 „”、单引号使用 ‚’"),
    mk("HR_COMMA_INSIDE_QUOTE", "逗号误放引号内", `,[”’]`, "克罗地亚语逗号总是放在引号外面"),
  ],
  sr: [
    mk("SR_WRONG_QUOTES", "错误引号(应为 „”)", `[«»“'"‟]`, "塞尔维亚语双引号应使用 „”"),
    mk("SR_COMMA_INSIDE_QUOTE", "逗号误放引号内", `,[”’]`, "逗号应放在引号外面"),
  ],
  ro: [
    mk("RO_WRONG_QUOTES", "错误引号(应为 „” 与 «»)", `["“'ˮ‟ʺ‘’]`, "罗马尼亚语双引号为 „”、单引号为 «»"),
    mk("RO_COMMA_INSIDE_QUOTE", "逗号误放引号内", `,[”»]`, "罗马尼亚语逗号应放在引号外面"),
  ],
  hu: [
    mk("HU_WRONG_QUOTES", "错误引号(应为 „” 与 »«)", `["“'ˮ‟]`, "马扎尔语双引号为 „”、单引号为 »«"),
    mk("HU_COMMA_INSIDE_QUOTE", "逗号误放引号内", `,[”«]`, "马扎尔语逗号应放在引号外面"),
  ],
  de: [
    mk("DE_WRONG_QUOTES", "错误引号(德语应为 „“ 与 ‚‘)", `[«»”'"]`, "德语双引号为 „“、单引号为 ‚‘"),
    mk("DE_COMMA_INSIDE_QUOTE", "逗号误放引号内", `,[“‘]`, "德语逗号应放在后引号外面"),
  ],
  pt: [
    mk("PT_WRONG_QUOTES", "残留竖直引号或角引号", `[‟"'«»]`, "葡语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  es: [
    mk("ES_WRONG_QUOTES", "残留竖直引号或角引号", `["'»«„‟ʺ]`, "西语应使用蝌蚪引号 “” 与 ‘’"),
    mk("ES_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,][”’]`, "西语逗号与句号应放在引号后面"),
  ],
  it: [
    mk("IT_WRONG_QUOTES", "残留竖直引号或角引号", `["'ˮ‟«»]`, "意语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  nl: [
    mk("NL_WRONG_QUOTES", "残留竖直引号或角引号", `["'»«„‟ʺ]`, "荷兰语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  gr: [
    mk("GR_WRONG_QUOTES", "残留竖直引号", `["'ˮ‟ʺ]`, "希腊语双引号用 «»、单引号用 “”"),
    mk("GR_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,][»”]`, "希腊语句号与逗号应放在引号外"),
  ],
  hi: [
    mk("HI_WRONG_QUOTES", "残留竖直引号或角引号", `["'«»„]`, "印地语应使用蝌蚪引号 “” 与 ‘’"),
    mk("HI_PUNCT_OUTSIDE_QUOTE", "句号(।)/逗号误放引号外", `[”’][,।]`, "印地语逗号与句号(।)应放在引号里面"),
  ],
  ne: [
    mk("NE_WRONG_QUOTES", "残留竖直引号或角引号", `[«»'"‟ˮ]`, "尼泊尔语应使用蝌蚪引号 “” 与 ‘’"),
    mk("NE_PUNCT_OUTSIDE_QUOTE", "句号(।)/逗号误放引号外", `[”’][,।]`, "尼泊尔语逗号与句号(।)应放在引号里面"),
  ],
  th: [
    mk("TH_WRONG_QUOTES", "残留竖直引号或角引号", `[«»'"‟ˮ]`, "泰语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  my: [
    mk("MY_WRONG_QUOTES", "残留竖直引号或角引号", `["'»«„]`, "缅甸语应使用蝌蚪引号 “” 与 ‘’"),
    mk("MY_WESTERN_PUNCT", "误用西文问号/叹号/分号", `[?!;]`, "缅甸语正文不使用西文 ? ! ;"),
  ],
  km: [
    mk("KM_WRONG_QUOTES", "残留竖直引号", `["'„]`, "高棉语双引号用 «»、单引号用 “”"),
    mk("KM_PERIOD_INSIDE_QUOTE", "句号(។)误放双引号内", `។»`, "高棉语句号 ។ 应放在双引号 » 外面"),
  ],
  lo: [
    mk("LO_WRONG_QUOTES", "残留竖直引号或角引号", `["'«»„]`, "老挝语应使用蝌蚪引号 “” 与 ‘’"),
    mk("LO_PUNCT_INSIDE_QUOTE", "逗号/句号误放引号内", `[,.][”’]`, "老挝语逗号和句号应放在引号外面", [`\\.\\.\\.`]),
  ],
  vi: [
    mk("VI_WRONG_QUOTES", "残留竖直引号或角引号", `[«»'"‟ˮ]`, "越南语应使用蝌蚪引号 “” 与 ‘’"),
    mk("VI_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", `[.,][”’]`, "越南语句号、逗号应放在引号外"),
  ],
  id: [
    mk("ID_WRONG_QUOTES", "残留竖直引号或角引号", `[«»'"‟ˮ]`, "印尼语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  tl: [
    mk("TL_WRONG_QUOTES", "残留竖直引号或角引号", `["'„‟ʺ»«]`, "菲语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  hmn: [
    mk("HMN_WRONG_QUOTES", "残留竖直引号或角引号", `["'„‟ʺ»«]`, "苗语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  sw: [
    mk("SW_WRONG_QUOTES", "残留竖直引号或角引号", `["'„‟ʺ»«]`, "斯瓦希里语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  ar: [
    mk("AR_WRONG_QUOTES", "误用蝌蚪引号/角引号(阿语统一用竖直双引号 \")", `[«»“”ˮ‟ʺ‘’]`, "阿拉伯语统一使用竖直双引号 \""),
    mk("AR_LATIN_PUNCT", "阿文后误用西文逗号/分号/问号", `[\\u0600-\\u06FF]\\s*[,;?]`, "阿拉伯语应使用 ، ؛ ؟"),
  ],
  he: [
    mk("HE_WRONG_QUOTES", "误用蝌蚪引号/角引号(希伯来语应用竖直引号)", `[“”‘’״«»]`, "希伯来语使用竖直引号 \" / '"),
  ],
  ko: [
    mk("KO_WRONG_QUOTES", "残留竖直引号或角引号", `["'«»„]`, "韩语应使用『』、“”、‘’、≪≫、＜＞"),
  ],
  ja: [
    mk("JA_HALFWIDTH_QUOTES", "误用西文引号", `["'“”‘’]`, "日语引号应使用「」与『』"),
  ],
  mn: [
    mk("MN_WRONG_QUOTES", "残留竖直引号或角引号", `["'«»„]`, "蒙语应使用蝌蚪引号 “” 与 ‘’"),
  ],
  hy: [
    mk("HY_WRONG_QUOTES", "误用非角引号(亚美尼亚语统一用 «»)", `[‟"'“”‘’„‚]`, "亚美尼亚语单双引号统一使用 «»"),
  ],
  ka: [
    mk("KA_WRONG_QUOTES", "残留竖直引号", `["'‘’]`, "格鲁吉亚语双引号用 „ “、单引号用 «»"),
  ],
};

const LANG_PAIR_CHECKS: Record<string, Array<[string, string, string]>> = {
  fr: [["(", ")", "圆括号()"], ["«", "»", "法语双引号«»"]],
  sk: [["(", ")", "圆括号()"], ["„", "“", "双引号„“"]],
  de: [["(", ")", "圆括号()"], ["„", "“", "双引号„“"]],
  bg: [["(", ")", "圆括号()"], ["„", "“", "双引号„“"]],
  ka: [["(", ")", "圆括号()"], ["„", "“", "双引号„“"], ["«", "»", "单引号«»"]],
  pl: [["(", ")", "圆括号()"], ["„", "”", "双引号„”"], ["»", "«", "单引号»«"]],
  hu: [["(", ")", "圆括号()"], ["„", "”", "双引号„”"], ["»", "«", "单引号»«"]],
  ro: [["(", ")", "圆括号()"], ["„", "”", "双引号„”"], ["«", "»", "单引号«»"]],
  sr: [["(", ")", "圆括号()"], ["„", "”", "双引号„”"]],
  hr: [["(", ")", "圆括号()"], ["„", "”", "双引号„”"]],
  ru: [["(", ")", "圆括号()"], ["«", "»", "双引号«»"]],
  uk: [["(", ")", "圆括号()"], ["«", "»", "双引号«»"]],
  gr: [["(", ")", "圆括号()"], ["«", "»", "双引号«»"]],
  km: [["(", ")", "圆括号()"], ["«", "»", "双引号«»"]],
  hy: [["(", ")", "圆括号()"], ["«", "»", "引号«»"]],
  es: [["(", ")", "圆括号()"], ["“", "”", "双引号“”"], ["¿", "?", "西语问号¿?"], ["¡", "!", "西语感叹号¡!"]],
  ja: [["（", "）", "全角括号（）"], ["「", "」", "单引号「」"], ["『", "』", "双引号『』"]],
  ko: [["(", ")", "圆括号()"], ["『", "』", "框引号『』"], ["“", "”", "双引号“”"]],
};

/**
 * Parse custom regex inspection rules from a Google Doc / Word punctuation manual's `正则表达式` section.
 */
export function parseCustomRegexRulesFromManualLines(
  lines: string[],
  langCode: string,
): PunctRegexRuleSpec[] {
  const code = normCode(langCode) || "gen";
  let startIdx = 0;
  for (let i = 0; i < lines.length; i += 1) {
    if (lines[i].trim().length <= 32 && /正则|常規表達式|公式|regex/i.test(lines[i])) {
      startIdx = i;
      break;
    }
  }
  const out: PunctRegexRuleSpec[] = [];
  const seen = new Set<string>();
  for (const rawLn of lines.slice(startIdx)) {
    const ln = rawLn.trim();
    if (!ln || /剪切|替换空白|先去掉|先把|涂上颜色|👉/.test(ln)) continue;
    const kv = /^(?:[0-9①-⑮]+[.、）)]*\s*)?([^：:\n]{2,36}?)[：:]\s*([^\n]+)$/.exec(ln);
    if (!kv) continue;
    const label = kv[1].trim();
    const expr = kv[2].split(/\s*(?:👈|👉|【|（注意|注意：|备注：)/)[0]?.trim() ?? "";
    if (expr.length < 2 || expr.length > 140 || /\^[plst13#]/.test(expr) || seen.has(expr)) continue;
    if (!/(\[[^\]]+\]|\\[sdwSDW]|^\^|\$$|\(\?<|\(\?!)/.test(expr)) continue;
    try {
      const rx = new RegExp(expr, "u");
      if (rx.test("")) continue;
      seen.add(expr);
      out.push({
        ruleId: `${code.toUpperCase()}_DOC_${out.length + 1}`,
        name: label,
        pattern: expr,
        description: "来自语种标点文档正则项",
        caseSensitive: true,
      });
    } catch {
      // skip non-JS regex
    }
  }
  return out;
}

/**
 * Inspect target-language cell text against built-in + optional cloud-manual regex rules & pair balance.
 */
export function inspectTextWithLanguagePunctRegex(
  cellText: string,
  rule: PunctuationRule,
  extraRules: PunctRegexRuleSpec[] = [],
  sourceZh = "",
): PunctRegexIssue[] {
  if (!cellText || cellText.includes("[待")) return [];
  const code = normCode(rule.langCode);
  const rules = [...(BUILTIN_INSPECTION_RULES[code] ?? []), ...extraRules];
  const issues: PunctRegexIssue[] = [];

  for (const spec of rules) {
    let rx: RegExp;
    try {
      rx = new RegExp(spec.pattern, spec.caseSensitive === false ? "giu" : "gu");
    } catch {
      continue;
    }
    let work = cellText;
    if (spec.maskPatterns) {
      for (const mp of spec.maskPatterns) {
        try {
          work = work.replace(new RegExp(mp, "gu"), (m) => "\uE000".repeat(m.length));
        } catch {
          // ignore
        }
      }
    }
    let hits = 0;
    for (const m of work.matchAll(rx)) {
      const idx = m.index ?? 0;
      const rawHit = cellText.slice(idx, idx + m[0].length);
      const l = Math.max(0, idx - 14);
      const r = Math.min(cellText.length, idx + m[0].length + 14);
      issues.push({
        ruleId: spec.ruleId,
        ruleName: spec.name,
        matchedText: rawHit,
        contextSnippet: `${l > 0 ? "…" : ""}${cellText.slice(l, idx)}【${rawHit}】${cellText.slice(idx + m[0].length, r)}${r < cellText.length ? "…" : ""}`,
        description: spec.description,
      });
      hits += 1;
      if (hits >= 2) break;
    }
  }

  // Pair symmetry check (brackets & language-specific quotes)
  const pairs = LANG_PAIR_CHECKS[code] ?? [["(", ")", "圆括号()"]];
  const zhQuotesBalanced =
    !sourceZh || [...sourceZh].filter((c) => c === "“").length === [...sourceZh].filter((c) => c === "”").length;
  for (const [op, cl, label] of pairs) {
    if (op === cl) continue;
    const cOpen = cellText.split(op).length - 1;
    const cClose = cellText.split(cl).length - 1;
    if (cOpen !== cClose) {
      if (op !== "(" && op !== "（" && !zhQuotesBalanced) continue;
      issues.push({
        ruleId: `${code.toUpperCase()}_PAIR`,
        ruleName: `${label}数量不成对`,
        matchedText: `${op}×${cOpen}/${cl}×${cClose}`,
        contextSnippet: cellText.slice(0, 48),
        description: `左 ${op}(${cOpen}) 与右 ${cl}(${cClose}) 数量不一致`,
      });
    }
  }

  return issues;
}
