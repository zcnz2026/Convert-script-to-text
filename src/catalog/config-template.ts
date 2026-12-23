import type { RichSheetGrid } from "./catalog-types";
import { buildStyledXlsxWorkbook, type StyledSheetTab } from "./config-xlsx-writer";
import { BUILTIN_PUNCTUATION_RULES, resolvePunctuationRule } from "./lang-presets";
import type {
  BibleCitationMode,
  LanguageResourceLinks,
  PeriodPlacementMode,
  PunctuationRule,
} from "../types/domain";
import {
  type CloudWorkspaceConfig,
  DEFAULT_LANG_SHEET_COLS,
  DEFAULT_SHARED_SHEETS_CONFIG,
  DEFAULT_SOURCE_COL_CONFIG,
  type PerLanguageSheetColumnConfig,
  type SharedSheetsConfig,
  type SourceScriptColumnConfig,
} from "../types/schema-config";

export const CONFIG_TEMPLATE_SHEET_NAMES = {
  links: "1_资料表链接",
  cols: "2_表内列位置定位",
  rules: "3_标点规则(内置可微调)",
} as const;

const SHARED_LINK_ROWS: Array<{
  label: string;
  field: keyof Pick<
    SharedSheetsConfig,
    | "taskMasterUrl"
    | "reportFilterMasterUrl"
    | "commonTermsUrl"
    | "wordCitationsUrl"
    | "hymnCitationsUrl"
    | "lordsPrayerUrl"
    | "rosterUrl"
  >;
  note: string;
}> = [
  { label: "公共-任务表格", field: "taskMasterUrl", note: "含「各语种链接」(F/G/圣经)与「★各语种特殊点」" },
  { label: "公共-2026报道类剧本筛选列", field: "reportFilterMasterUrl", note: "报道类主持人男女、导语/结语、代讲3档声明" },
  { label: "公共-新常用语", field: "commonTermsUrl", note: "含「全能神说」及书卷级摘自（词汇表-新常用语）" },
  { label: "公共-话在肉身显现摘自", field: "wordCitationsUrl", note: "词汇表-话在肉身显现摘自202210（视频朗诵/字幕带）" },
  { label: "公共-诗歌LRC摘自", field: "hymnCitationsUrl", note: "词汇表-诗歌LRC摘自新版" },
  { label: "公共-主祷文", field: "lordsPrayerUrl", note: "主祷文202605（A列语种、B列整段全文）" },
  { label: "公共-人名教会名库", field: "rosterUrl", note: "报道人名与教会名库（可选，按最新期号匹配）" },
];

type TableRowPair = { guide: string[]; values: string[] };

function makePair(scope: string, tableName: string, guideCols: string[], valueCols: string[]): TableRowPair {
  return {
    guide: [`${scope}(说明)`, tableName, ...guideCols],
    values: [scope, tableName, ...valueCols],
  };
}

function buildSourcePair(scope: string, s: SourceScriptColumnConfig): TableRowPair {
  return makePair(
    scope,
    "源剧本",
    ["表头行", "Line", "In Time", "Out Time", "Character", "Chinese", "English底", "Target Language", "Note", "备注", "送翻备注", "筛选列", "需要摘", "输出工具提示列"],
    [String(s.headerRowNumber), s.lineCol, s.inTimeCol, s.outTimeCol, s.characterCol, s.chineseCol, s.englishCol, s.targetLangCol, s.noteCol, s.remarkCol, s.sendRemarkCol, s.filterCol, s.needExtractCol, s.outputHintCol],
  );
}

function buildPerLangPairs(scope: string, c: PerLanguageSheetColumnConfig): TableRowPair[] {
  return [
    makePair(
      scope,
      "摘自汇总",
      [
        "表头行",
        "中文括号摘自",
        "中文单行摘自",
        "中文篇目(无填无)",
        "英文篇目(无填无)",
        "外文篇目",
        "单篇Google文档链接",
        "外文破折号版",
        "外文括号版",
        "外文from字幕版",
        "卷四破折号版",
        "卷四括号版",
        "诗歌摘自版",
      ],
      [
        String(c.catalogHeaderRow),
        c.catalogZhBracketCol,
        c.catalogZhLineCol,
        c.catalogZhTitleCol || "无",
        c.catalogEnTitleCol || "无",
        c.catalogTargetTitleCol,
        c.catalogDocLinkCol,
        c.catalogTargetCiteCol,
        c.catalogTargetBracketCiteCol,
        c.catalogTargetSubtitleBandCiteCol,
        c.catalogTargetVol4ShortCiteCol ?? "",
        c.catalogTargetVol4ShortBracketCiteCol ?? "",
        c.catalogTargetHymnCiteCol ?? "",
      ],
    ),
    makePair(
      scope,
      "特殊摘自",
      ["表头行", "中文列", "英文列", "外文列", "备注列(文章用/朗诵)"],
      [
        String(c.specialHeaderRow ?? 1),
        c.specialZhCol ?? "A",
        c.specialEnCol ?? "B",
        c.specialTargetCol ?? "C",
        c.specialNoteCol ?? "D",
      ],
    ),
    makePair(
      scope,
      "基督教圣经",
      ["表头行", "章节列", "中文经文列", "英文经文列", "外文经文列", "备注/来源列(无留空)"],
      [String(c.bibleHeaderRow), c.bibleChapterCol, c.bibleZhCol, c.bibleEnCol, c.bibleTargetCol, c.bibleSourceCol],
    ),
    makePair(
      scope,
      "神话诗歌目录",
      ["表头行", "中文题目列", "英文题目列", "外文题目列", "单首云端链接列(无留空)"],
      [String(c.hymnHeaderRow), c.hymnZhCol, c.hymnEnCol, c.hymnTargetCol, c.hymnDocLinkCol ?? ""],
    ),
    makePair(
      scope,
      "教会诗歌目录",
      ["表头行", "中文题目列", "英文题目列", "外文题目列", "单首云端链接列(无留空)"],
      [
        String(c.churchHymnHeaderRow ?? 2),
        c.churchHymnZhCol ?? "D",
        c.churchHymnEnCol ?? "E",
        c.churchHymnTargetCol ?? "F",
        c.churchHymnDocLinkCol ?? "K",
      ],
    ),
    makePair(
      scope,
      "俗语表",
      ["表头行", "中文列", "英文列1", "英文列2", "外文列"],
      [String(c.idiomHeaderRow), c.idiomZhCol, c.idiomEn1Col, c.idiomEn2Col, c.idiomTargetCol],
    ),
    makePair(
      scope,
      "单篇神话文档",
      ["固定填1", "中文第几列", "英文第几列", "外文第几列"],
      ["1", String(c.manuscriptZhColIndex), String(c.manuscriptEnColIndex), String(c.manuscriptTargetColIndex)],
    ),
  ];
}

const PERIOD_TO_ZH: Record<PeriodPlacementMode, string> = {
  outside: "引号外",
  inside: "引号内",
  sentence_inside_phrase_outside: "整句在内短语在外",
};

const BIBLE_TO_ZH: Record<BibleCitationMode, string> = {
  same_as_english: "同英文规则",
  period_inside_quote_no_trailing: "引号内且末尾无句点",
};

export function buildConfigTemplateXlsx(current?: Partial<CloudWorkspaceConfig>): Uint8Array {
  const sourceCols = { ...DEFAULT_SOURCE_COL_CONFIG, ...(current?.sourceCols ?? {}) };
  const sharedSheets = { ...DEFAULT_SHARED_SHEETS_CONFIG, ...(current?.sharedSheets ?? {}) };
  const rulesList = current?.rules?.length ? current.rules : BUILTIN_PUNCTUATION_RULES;
  const langs = [
    ...new Set([
      ...rulesList.map((r) => r.langName),
      ...BUILTIN_PUNCTUATION_RULES.map((r) => r.langName),
      ...Object.keys(current?.linksByLang ?? {}),
      ...Object.keys(current?.colsByLang ?? {}),
    ]),
  ];

  const populatedSharedRows = SHARED_LINK_ROWS.filter((item) => Boolean(sharedSheets[item.field]?.trim()));

  const linksTab: StyledSheetTab = {
    title: CONFIG_TEMPLATE_SHEET_NAMES.links,
    colWidths: [18, 38, 36, 34, 34, 34, 34, 30, 30, 30, 34, 18, 36],
    rows: [
      {
        style: 1,
        cells: [
          "语种",
          "1. 摘自汇总（含单篇链接列）",
          "2. 特殊摘自（含“全能神说”等引导词）",
          "3. 基督教圣经",
          "4. 神话诗歌目录",
          "5. 教会诗歌目录",
          "6. 俗语/撒但毒素表（选填，多张用;隔开）",
          "7. 圣经网备选（选填）",
          "8. 天主教圣经（选填）",
          "9. 数字、字母表（选填）",
          "10. 零散片段/神的交通Word（选填）",
        ],
      },
      {
        style: 3,
        cells: [
          "示例-越南语(自动忽略)",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=摘自汇总子表ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=特殊摘自子表ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=基督教圣经子表ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=神话诗歌子表ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=教会诗歌子表ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=俗语子表1;https://docs.google.com/spreadsheets/d/表格ID/edit#gid=新增俗语子表2",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=越南语圣经网ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=天主教圣经ID",
          "https://docs.google.com/spreadsheets/d/表格ID/edit#gid=数字字母ID",
          "https://docs.google.com/document/d/零散片段文档ID/edit",
        ],
      },
      ...langs.map((l) => {
        const lk = current?.linksByLang?.[l];
        return {
          style: 0,
          cells: [
            l,
            lk?.articleCatalogUrl ?? "",
            lk?.specialCitationsUrl ?? lk?.extraCitationSheetUrl ?? "",
            lk?.bibleSheetUrl ?? "",
            lk?.wordHymnDirUrl ?? lk?.hymnSheetUrl ?? "",
            lk?.churchHymnDirUrl ?? "",
            lk?.idiomSheetUrl ?? "",
            lk?.onlineBibleBackupUrl ?? "",
            lk?.catholicBibleUrl ?? "",
            lk?.digitsSheetUrl ?? "",
            lk?.fellowshipDocUrl ?? "",
          ],
        };
      }),
      ...populatedSharedRows.map((item) => ({
        style: 3,
        cells: [item.label, sharedSheets[item.field] ?? "", "", "", "", "", "", "", "", "", item.note],
      })),
    ],
  };

  const colPairs: TableRowPair[] = [];
  if (!Object.keys(current?.colsByLang ?? {}).length) {
    colPairs.push(
      makePair(
        "越南语(示例)",
        "摘自汇总",
        ["表头行", "中文括号", "中文单行", "中文篇名", "英文篇名", "越语篇名", "单篇链接(I)", "破折号版(L)", "括号版(N)", "from版(M)", "卷四破折号(R)", "卷四括号(S)", "诗歌摘自(O)"],
        ["1", "B", "A", "无", "无", "E", "I", "L", "N", "M", "R", "S", "O"],
      ),
      makePair(
        "越南语(示例)",
        "特殊摘自",
        ["表头行", "中文列", "英文列", "越语列", "备注列(文章用/朗诵)"],
        ["1", "A", "B", "C", "D"],
      ),
      makePair(
        "越南语(示例)",
        "基督教圣经",
        ["表头行", "章节列(C)", "中文经文(D)", "英文经文(E)", "越语经文(F)", "备注列(G)"],
        ["1", "C", "D", "E", "F", "G"],
      ),
      makePair(
        "越南语(示例)",
        "神话诗歌目录",
        ["表头行", "中文题目(B)", "英文题目(C)", "越语题目(D)", "单首云端链接(F)"],
        ["1", "B", "C", "D", "F"],
      ),
      makePair(
        "越南语(示例)",
        "教会诗歌目录",
        ["表头行(第2行)", "中文题目(D)", "英文题目(E)", "越语题目(F)", "单首云端链接(K)"],
        ["2", "D", "E", "F", "K"],
      ),
    );
  }
  colPairs.push(
    buildSourcePair("默认", sourceCols),
    ...buildPerLangPairs("默认", DEFAULT_LANG_SHEET_COLS),
  );

  const tableKeyGroups: Array<Array<keyof PerLanguageSheetColumnConfig>> = [
    ["catalogHeaderRow", "catalogZhBracketCol", "catalogTargetCiteCol", "catalogTargetBracketCiteCol", "catalogDocLinkCol"],
    ["specialHeaderRow", "specialZhCol", "specialTargetCol"],
    ["bibleHeaderRow", "bibleChapterCol", "bibleZhCol", "bibleTargetCol"],
    ["hymnHeaderRow", "hymnZhCol", "hymnTargetCol", "hymnDocLinkCol"],
    ["churchHymnHeaderRow", "churchHymnZhCol", "churchHymnTargetCol", "churchHymnDocLinkCol"],
    ["idiomHeaderRow", "idiomZhCol", "idiomTargetCol"],
    ["manuscriptZhColIndex", "manuscriptEnColIndex", "manuscriptTargetColIndex"],
  ];

  for (const [lang, cfg] of Object.entries(current?.colsByLang ?? {})) {
    const merged = { ...DEFAULT_LANG_SHEET_COLS, ...cfg };
    const pairs = buildPerLangPairs(lang, merged);
    const activePairs = pairs.filter((p, idx) => {
      const def = buildPerLangPairs("默认", DEFAULT_LANG_SHEET_COLS)[idx];
      const hasExplicitKey = (tableKeyGroups[idx] ?? []).some((k) => cfg[k] !== undefined);
      return hasExplicitKey || p.values.slice(2).join("|") !== def.values.slice(2).join("|");
    });
    colPairs.push(...activePairs);
  }

  const colsTab: StyledSheetTab = {
    title: CONFIG_TEMPLATE_SHEET_NAMES.cols,
    colWidths: [18, 18, 10, 12, 12, 12, 12, 12, 12, 14, 12, 12, 12, 12, 12, 14],
    rows: [
      { style: 1, cells: ["语系（默认=全语种通用）", "表格名称", "表头行", "列1", "列2", "列3", "列4", "列5", "列6", "列7", "列8", "列9", "列10", "列11", "列12", "列13"] },
      ...colPairs.flatMap((p) => [
        { style: 2, cells: p.guide },
        { style: 0, cells: p.values },
      ]),
    ],
  };

  const rulesTab: StyledSheetTab = {
    title: CONFIG_TEMPLATE_SHEET_NAMES.rules,
    colWidths: [14, 18, 8, 8, 10, 10, 10, 10, 8, 10, 12, 16, 14, 18, 18, 14, 14],
    rows: [
      {
        style: 1,
        cells: [
          "语系", "识别别名", "左双引号", "右双引号", "内层左单引号", "内层右单引号",
          "三级引号左", "三级引号右", "撇号", "剧本省略号", "逗号在引号内", "句号位置",
          "句号+引号位置", "问号、感叹号+引号句号位置", "圣经摘自句点", "仅单排通用摘自", "句末句号(无填无)",
        ],
      },
      ...langs.map((l) => {
        const r = resolvePunctuationRule(l, rulesList);
        return {
          style: 0,
          cells: [
            r.langName,
            r.aliases.join("、"),
            r.doubleOpen,
            r.doubleClose,
            r.singleOpen || "无",
            r.singleClose || "无",
            r.tertiaryOpen || "无",
            r.tertiaryClose || "无",
            r.apostrophe || "无",
            r.ellipsis,
            r.commaInsideQuote ? "是" : "否",
            PERIOD_TO_ZH[r.periodMode],
            r.periodQuotePattern || "",
            r.exclamQuestionQuotePattern || "",
            BIBLE_TO_ZH[r.bibleCitationMode],
            r.singleCitationRowOnly ? "是" : "否",
            r.sentencePeriodChar === "" ? "无" : (r.sentencePeriodChar ?? "."),
          ],
        };
      }),
    ],
  };

  return buildStyledXlsxWorkbook([linksTab, colsTab, rulesTab]);
}

const cellStr = (g: RichSheetGrid | undefined, r: number, c: number, raw = false) =>
  raw ? (g?.[r]?.[c]?.text ?? "") : (g?.[r]?.[c]?.text ?? "").trim();

const cellUrl = (g: RichSheetGrid | undefined, r: number, c: number) => {
  const cell = g?.[r]?.[c];
  return cell?.url?.startsWith("http") ? cell.url.trim() : (cell?.text ?? "").trim();
};

const isColOrNumToken = (s: string) => /^([A-Za-z]{1,2}|\d+|AUTO)$/i.test(s.trim());
const intVal = (s: string, fb: number) => {
  const n = Number.parseInt(s, 10);
  return Number.isFinite(n) && n > 0 ? n : fb;
};
const colVal = (s: string, fb: string) => (/^[A-Za-z]{1,2}$|^AUTO$/i.test(s) ? s.toUpperCase() : fb);
const optColVal = (s: string, fb: string) => {
  const t = (s || "").trim();
  if (!t || /^(无|空|none|-|—)$/i.test(t)) return "";
  return /^[A-Za-z]{1,2}$/i.test(t) ? t.toUpperCase() : fb;
};

function findSheet(map: Map<string, RichSheetGrid>, exact: string, prefixes: string[]): RichSheetGrid | undefined {
  if (map.has(exact)) return map.get(exact);
  for (const [k, v] of map.entries()) {
    const tk = k.trim();
    if (tk === exact || prefixes.some((p) => tk.startsWith(p))) return v;
  }
  return undefined;
}

function isGuideRow(scope: string, values: string[]): boolean {
  if (/说明|表头|备注|标题/i.test(scope)) return true;
  if (/^越南语\s*[（(]\s*示例\s*[)）]$/i.test(scope.trim())) return true;
  const nonEmpty = values.filter(Boolean);
  return nonEmpty.length > 0 && nonEmpty.every((v) => !isColOrNumToken(v));
}

function normalizeScopeLangName(rawScope: string): string {
  const cleaned = rawScope.replace(/[（(]\s*示例\s*[)）]/gi, "").trim();
  if (/^(默认|通用|全部|ALL|公共)$/i.test(cleaned)) return cleaned;
  const matched = BUILTIN_PUNCTUATION_RULES.find((r) =>
    r.aliases.some((a) => a.toLowerCase() === cleaned.toLowerCase()),
  );
  return matched ? matched.langName : cleaned;
}

function applyColumnRow(
  scope: string,
  tableName: string,
  vals: string[],
  sourceCols: SourceScriptColumnConfig,
  sharedSheets: SharedSheetsConfig,
  defaultLangCols: PerLanguageSheetColumnConfig,
  langOverrides: Map<string, Partial<PerLanguageSheetColumnConfig>>,
): void {
  const isDefault = /^(默认|通用|全部|ALL|公共)$/i.test(scope);
  const t = tableName.replace(/\s+/g, "");

  if (t.includes("源剧本") || t.includes("剧本")) {
    const next: SourceScriptColumnConfig = {
      ...sourceCols,
      headerRowNumber: intVal(vals[0], sourceCols.headerRowNumber),
      lineCol: colVal(vals[1], sourceCols.lineCol),
      inTimeCol: colVal(vals[2], sourceCols.inTimeCol),
      outTimeCol: colVal(vals[3], sourceCols.outTimeCol),
      characterCol: colVal(vals[4], sourceCols.characterCol),
      chineseCol: colVal(vals[5], sourceCols.chineseCol),
      englishCol: colVal(vals[6], sourceCols.englishCol),
      targetLangCol: colVal(vals[7], sourceCols.targetLangCol),
      noteCol: colVal(vals[8], sourceCols.noteCol),
      remarkCol: colVal(vals[9], sourceCols.remarkCol),
      sendRemarkCol: colVal(vals[10], sourceCols.sendRemarkCol),
      filterCol: colVal(vals[11], sourceCols.filterCol),
      needExtractCol: colVal(vals[12], sourceCols.needExtractCol),
      outputHintCol: colVal(vals[13], sourceCols.outputHintCol),
    };
    const changedFromDefault = (["lineCol", "inTimeCol", "outTimeCol", "characterCol", "chineseCol", "englishCol", "targetLangCol", "noteCol", "remarkCol", "sendRemarkCol", "filterCol", "needExtractCol"] as const).some(
      (k) => next[k] !== DEFAULT_SOURCE_COL_CONFIG[k],
    );
    if (changedFromDefault) next.autoDetectByHeader = false;
    Object.assign(sourceCols, next);
    return;
  }

  if (t.includes("新常用语") || t.includes("常用语")) {
    sharedSheets.commonTermsHeaderRow = intVal(vals[0], sharedSheets.commonTermsHeaderRow);
    sharedSheets.commonTermsZhCol = colVal(vals[1], sharedSheets.commonTermsZhCol);
    sharedSheets.commonTermsEnCol = colVal(vals[2], sharedSheets.commonTermsEnCol);
    sharedSheets.commonTermsNoteCol = colVal(vals[3], sharedSheets.commonTermsNoteCol);
    return;
  }
  if (t.includes("话在肉身显现")) {
    sharedSheets.wordCitationsHeaderRow = intVal(vals[0], sharedSheets.wordCitationsHeaderRow);
    sharedSheets.wordCitationsZhDashCol = colVal(vals[1], sharedSheets.wordCitationsZhDashCol);
    sharedSheets.wordCitationsZhBandCol = colVal(vals[2], sharedSheets.wordCitationsZhBandCol);
    sharedSheets.wordCitationsEnReadCol = colVal(vals[3], sharedSheets.wordCitationsEnReadCol);
    sharedSheets.wordCitationsEnBandCol = colVal(vals[4], sharedSheets.wordCitationsEnBandCol);
    return;
  }
  if (isDefault && (t.includes("诗歌LRC") || t.includes("诗歌摘自"))) {
    sharedSheets.hymnCitationsHeaderRow = intVal(vals[0], sharedSheets.hymnCitationsHeaderRow);
    sharedSheets.hymnCitationsZhCol = colVal(vals[1], sharedSheets.hymnCitationsZhCol);
    sharedSheets.hymnCitationsEnCol = colVal(vals[2], sharedSheets.hymnCitationsEnCol);
    return;
  }
  if (t.includes("主祷文")) {
    sharedSheets.lordsPrayerHeaderRow = intVal(vals[0], sharedSheets.lordsPrayerHeaderRow);
    sharedSheets.lordsPrayerZhCol = colVal(vals[1], sharedSheets.lordsPrayerZhCol);
    sharedSheets.lordsPrayerEnCol = colVal(vals[2], sharedSheets.lordsPrayerEnCol);
    return;
  }
  if (t.includes("人名") || t.includes("教会名")) {
    sharedSheets.rosterHeaderRow = intVal(vals[0], sharedSheets.rosterHeaderRow);
    sharedSheets.rosterZhCol = colVal(vals[1], sharedSheets.rosterZhCol);
    sharedSheets.rosterEnCol = colVal(vals[2], sharedSheets.rosterEnCol);
    sharedSheets.rosterEpisodeCol = colVal(vals[3], sharedSheets.rosterEpisodeCol);
    return;
  }

  const patch: Partial<PerLanguageSheetColumnConfig> = {};
  if (t.includes("摘自汇总") || t.includes("六本书") || t.includes("书籍目录")) {
    patch.catalogHeaderRow = intVal(vals[0], defaultLangCols.catalogHeaderRow);
    patch.catalogZhBracketCol = optColVal(vals[1], defaultLangCols.catalogZhBracketCol);
    patch.catalogZhLineCol = optColVal(vals[2], defaultLangCols.catalogZhLineCol);
    patch.catalogZhTitleCol = optColVal(vals[3], defaultLangCols.catalogZhTitleCol);
    patch.catalogEnTitleCol = optColVal(vals[4], defaultLangCols.catalogEnTitleCol);
    patch.catalogTargetTitleCol = optColVal(vals[5], defaultLangCols.catalogTargetTitleCol);
    patch.catalogDocLinkCol = optColVal(vals[6], defaultLangCols.catalogDocLinkCol);
    patch.catalogTargetCiteCol = optColVal(vals[7], defaultLangCols.catalogTargetCiteCol);
    patch.catalogTargetBracketCiteCol = optColVal(vals[8], defaultLangCols.catalogTargetBracketCiteCol);
    patch.catalogTargetSubtitleBandCiteCol = optColVal(vals[9], defaultLangCols.catalogTargetSubtitleBandCiteCol);
    patch.catalogTargetVol4ShortCiteCol = optColVal(vals[10], defaultLangCols.catalogTargetVol4ShortCiteCol ?? "");
    patch.catalogTargetVol4ShortBracketCiteCol = optColVal(vals[11], defaultLangCols.catalogTargetVol4ShortBracketCiteCol ?? "");
    patch.catalogTargetHymnCiteCol = optColVal(vals[12], defaultLangCols.catalogTargetHymnCiteCol ?? "");
  } else if (t.includes("特殊摘自")) {
    patch.specialHeaderRow = intVal(vals[0], defaultLangCols.specialHeaderRow ?? 1);
    patch.specialZhCol = colVal(vals[1], defaultLangCols.specialZhCol ?? "A");
    patch.specialEnCol = colVal(vals[2], defaultLangCols.specialEnCol ?? "B");
    patch.specialTargetCol = colVal(vals[3], defaultLangCols.specialTargetCol ?? "C");
    patch.specialNoteCol = optColVal(vals[4], defaultLangCols.specialNoteCol ?? "D");
  } else if (t.includes("单篇") || t.includes("神话文档")) {
    patch.manuscriptZhColIndex = intVal(vals[1], defaultLangCols.manuscriptZhColIndex);
    patch.manuscriptEnColIndex = intVal(vals[2], defaultLangCols.manuscriptEnColIndex);
    patch.manuscriptTargetColIndex = intVal(vals[3], defaultLangCols.manuscriptTargetColIndex);
  } else if (t.includes("圣经")) {
    patch.bibleHeaderRow = intVal(vals[0], defaultLangCols.bibleHeaderRow);
    patch.bibleChapterCol = colVal(vals[1], defaultLangCols.bibleChapterCol);
    patch.bibleZhCol = colVal(vals[2], defaultLangCols.bibleZhCol);
    patch.bibleEnCol = colVal(vals[3], defaultLangCols.bibleEnCol);
    patch.bibleTargetCol = colVal(vals[4], defaultLangCols.bibleTargetCol);
    patch.bibleSourceCol = optColVal(vals[5], defaultLangCols.bibleSourceCol);
  } else if (t.includes("俗语")) {
    patch.idiomHeaderRow = intVal(vals[0], defaultLangCols.idiomHeaderRow);
    patch.idiomZhCol = colVal(vals[1], defaultLangCols.idiomZhCol);
    patch.idiomEn1Col = colVal(vals[2], defaultLangCols.idiomEn1Col);
    patch.idiomEn2Col = colVal(vals[3], defaultLangCols.idiomEn2Col);
    patch.idiomTargetCol = colVal(vals[4], defaultLangCols.idiomTargetCol);
  } else if (t.includes("教会诗歌")) {
    patch.churchHymnHeaderRow = intVal(vals[0], defaultLangCols.churchHymnHeaderRow ?? 2);
    patch.churchHymnZhCol = colVal(vals[1], defaultLangCols.churchHymnZhCol ?? "D");
    patch.churchHymnEnCol = colVal(vals[2], defaultLangCols.churchHymnEnCol ?? "E");
    patch.churchHymnTargetCol = colVal(vals[3], defaultLangCols.churchHymnTargetCol ?? "F");
    patch.churchHymnDocLinkCol = optColVal(vals[4], defaultLangCols.churchHymnDocLinkCol ?? "K");
  } else if (t.includes("诗歌")) {
    patch.hymnHeaderRow = intVal(vals[0], defaultLangCols.hymnHeaderRow);
    patch.hymnZhCol = colVal(vals[1], defaultLangCols.hymnZhCol);
    patch.hymnEnCol = colVal(vals[2], defaultLangCols.hymnEnCol);
    patch.hymnTargetCol = colVal(vals[3], defaultLangCols.hymnTargetCol);
    patch.hymnDocLinkCol = optColVal(vals[4], defaultLangCols.hymnDocLinkCol ?? "");
  } else {
    return;
  }

  if (isDefault) Object.assign(defaultLangCols, patch);
  else langOverrides.set(scope, { ...(langOverrides.get(scope) ?? {}), ...patch });
}

function parsePeriodMode(raw: string, fallback: PeriodPlacementMode): PeriodPlacementMode {
  if (raw === "inside" || raw === "引号内") return "inside";
  if (raw === "outside" || raw === "引号外") return "outside";
  if (raw === "sentence_inside_phrase_outside" || raw.includes("整句在内")) return "sentence_inside_phrase_outside";
  return fallback;
}

function parseBibleMode(raw: string, fallback: BibleCitationMode): BibleCitationMode {
  if (raw === "same_as_english" || raw.includes("同英文")) return "same_as_english";
  if (raw === "period_inside_quote_no_trailing" || raw.includes("无句点") || raw.includes("引号里面")) {
    return "period_inside_quote_no_trailing";
  }
  return fallback;
}

function cleanQuoteToken(raw: string, fallback: string): string {
  const t = raw.trim();
  if (!t) return fallback;
  if (/^(无|none|-)$/i.test(t)) return "";
  if (t.length > 6) return fallback; // descriptive note cell (e.g. Korean/Arabic/Ukrainian note)
  return raw;
}

export function sanitizeSentencePeriodChar(raw: string | undefined, fallback?: string): string {
  const t = (raw ?? "").trim();
  if (/^(?:none|无)$/i.test(t)) return "";
  if (/^[.。।॥។။։۔]$/.test(t)) return t;
  const fb = (fallback ?? "").trim();
  if (fallback === "") return "";
  if (/^[.。।॥។။։۔]$/.test(fb)) return fb;
  return ".";
}

export function parseCloudConfigSheets(sheetsByName: Map<string, RichSheetGrid>): CloudWorkspaceConfig {
  const sourceCols: SourceScriptColumnConfig = { ...DEFAULT_SOURCE_COL_CONFIG };
  const sharedSheets: SharedSheetsConfig = { ...DEFAULT_SHARED_SHEETS_CONFIG };
  const defaultLangCols: PerLanguageSheetColumnConfig = { ...DEFAULT_LANG_SHEET_COLS };
  const linksByLang: Record<string, LanguageResourceLinks> = {};
  const langOverrides = new Map<string, Partial<PerLanguageSheetColumnConfig>>();
  const rulesMap = new Map<string, PunctuationRule>(BUILTIN_PUNCTUATION_RULES.map((r) => [r.langName, { ...r }]));

  const gLinks = findSheet(sheetsByName, CONFIG_TEMPLATE_SHEET_NAMES.links, ["1_资料表链接", "2_各语种资料表链接"]);
  if (gLinks) {
    const hdrTexts = (gLinks[0] || []).map((c) => (c?.text ?? "").trim());
    const isExplicit11Col = hdrTexts.some((h) => h.includes("神话诗歌") || h.includes("教会诗歌") || h.includes("1. 摘自汇总"));

    for (let r = 1; r < gLinks.length; r += 1) {
      const langName = cellStr(gLinks, r, 0);
      if (!langName || /^示例|^说明/i.test(langName)) continue;
      const url1 = cellUrl(gLinks, r, 1);
      if (/^公共|【公共】/.test(langName)) {
        if (langName.includes("任务表格")) sharedSheets.taskMasterUrl = url1;
        else if (langName.includes("报道")) sharedSheets.reportFilterMasterUrl = url1;
        else if (langName.includes("新常用语") || langName.includes("常用词汇")) sharedSheets.commonTermsUrl = url1;
        else if (langName.includes("话在肉身显现")) sharedSheets.wordCitationsUrl = url1;
        else if (langName.includes("诗歌")) sharedSheets.hymnCitationsUrl = url1;
        else if (langName.includes("主祷文")) sharedSheets.lordsPrayerUrl = url1;
        else if (langName.includes("人名") || langName.includes("教会名")) sharedSheets.rosterUrl = url1;
        continue;
      }

      if (isExplicit11Col) {
        const spUrl = cellUrl(gLinks, r, 2);
        const bibUrl = cellUrl(gLinks, r, 3);
        const wordHymnUrl = cellUrl(gLinks, r, 4);
        const churchHymnUrl = cellUrl(gLinks, r, 5);
        const idiomUrl = cellUrl(gLinks, r, 6);
        const onlineBibUrl = cellUrl(gLinks, r, 7);
        const cathBibUrl = cellUrl(gLinks, r, 8);
        const digitsUrl = cellUrl(gLinks, r, 9);
        const fellowUrl = cellUrl(gLinks, r, 10);

        linksByLang[langName] = {
          langName,
          articleCatalogUrl: url1,
          ...(spUrl.startsWith("http") ? { specialCitationsUrl: spUrl } : {}),
          bibleSheetUrl: bibUrl,
          ...(wordHymnUrl.startsWith("http") ? { wordHymnDirUrl: wordHymnUrl } : {}),
          ...(churchHymnUrl.startsWith("http") ? { churchHymnDirUrl: churchHymnUrl } : {}),
          idiomSheetUrl: idiomUrl,
          hymnSheetUrl: "",
          ...(onlineBibUrl.startsWith("http") ? { onlineBibleBackupUrl: onlineBibUrl } : {}),
          ...(cathBibUrl.startsWith("http") ? { catholicBibleUrl: cathBibUrl } : {}),
          ...(digitsUrl.startsWith("http") ? { digitsSheetUrl: digitsUrl } : {}),
          ...(fellowUrl.startsWith("http") ? { fellowshipDocUrl: fellowUrl } : {}),
          punctuationDocUrl: "",
          commonTermsUrl: "",
          godSaysUrl: "",
          lordsPrayerUrl: "",
          rosterSheetUrl: "",
        };
      } else {
        const extraRaw = cellUrl(gLinks, r, 5);
        const fellowshipRaw = cellUrl(gLinks, r, 6);
        linksByLang[langName] = {
          langName,
          articleCatalogUrl: url1,
          bibleSheetUrl: cellUrl(gLinks, r, 2),
          idiomSheetUrl: cellUrl(gLinks, r, 3),
          hymnSheetUrl: cellUrl(gLinks, r, 4),
          extraCitationSheetUrl: extraRaw.startsWith("http") ? extraRaw : undefined,
          ...(fellowshipRaw.startsWith("http") ? { fellowshipDocUrl: fellowshipRaw } : {}),
          punctuationDocUrl: "",
          commonTermsUrl: "",
          godSaysUrl: "",
          lordsPrayerUrl: "",
          rosterSheetUrl: "",
        };
      }
    }
  }

  const gCols = findSheet(sheetsByName, CONFIG_TEMPLATE_SHEET_NAMES.cols, ["2_表内列位置定位", "2_列位置"]);
  if (gCols) {
    for (let r = 1; r < gCols.length; r += 1) {
      const rawScope = cellStr(gCols, r, 0);
      const tableName = cellStr(gCols, r, 1);
      if (!rawScope || !tableName) continue;
      const vals = Array.from({ length: 14 }, (_v, idx) => cellStr(gCols, r, idx + 2));
      if (isGuideRow(rawScope, vals)) continue;
      const scope = normalizeScopeLangName(rawScope);
      if (!scope) continue;
      applyColumnRow(scope, tableName, vals, sourceCols, sharedSheets, defaultLangCols, langOverrides);
    }
  }

  const colsByLang: Record<string, Partial<PerLanguageSheetColumnConfig>> = {};
  const defaultDiffPatch: Partial<PerLanguageSheetColumnConfig> = {};
  for (const k of Object.keys(DEFAULT_LANG_SHEET_COLS) as Array<keyof PerLanguageSheetColumnConfig>) {
    if (defaultLangCols[k] !== DEFAULT_LANG_SHEET_COLS[k]) {
      (defaultDiffPatch as Record<string, unknown>)[k] = defaultLangCols[k];
    }
  }
  const defaultWasCustomized = Object.keys(defaultDiffPatch).length > 0;
  const langKeysToEmit = defaultWasCustomized
    ? new Set([...Object.keys(linksByLang), ...langOverrides.keys()])
    : new Set([...langOverrides.keys()]);
  for (const l of langKeysToEmit) {
    colsByLang[l] = { ...defaultDiffPatch, ...(langOverrides.get(l) ?? {}) };
  }

  const gRules = findSheet(sheetsByName, CONFIG_TEMPLATE_SHEET_NAMES.rules, ["3_标点规则", "4_各语种剧本标点规则"]);
  if (gRules) {
    const legacyOffset = cellStr(gRules, 0, 0).includes("代码") ? 1 : 0;
    const hdrRow = (gRules[0] || []).map((c) => (c?.text ?? "").trim());
    const findHdr = (re: RegExp, fb: number) => {
      const idx = hdrRow.findIndex((h) => re.test(h));
      return idx >= 0 ? idx : fb;
    };
    const hasTertiaryCols = hdrRow.some((h) => h.includes("三级引号"));
    const hasPatternCols = hdrRow.some((h) => h.includes("句号+引号"));
    const cApostrophe = findHdr(/撇号/, legacyOffset + (hasTertiaryCols ? 8 : 6));
    const cEllipsis = findHdr(/省略号/, cApostrophe + 1);
    const cComma = findHdr(/逗号/, cEllipsis + 1);
    const cPeriodMode = findHdr(/^句号位置$/, cComma + 1);
    const cPeriodPattern = hasPatternCols ? findHdr(/句号\+引号/, cPeriodMode + 1) : -1;
    const cExclamPattern = hasPatternCols ? findHdr(/感叹号/, cPeriodMode + 2) : -1;
    const cBibleMode = findHdr(/圣经/, hasPatternCols ? cPeriodMode + 3 : cPeriodMode + 1);
    const cSingleCite = findHdr(/单排|通用摘自/, cBibleMode + 1);
    const cPeriodChar = findHdr(/句末句号/, cSingleCite + 1);

    for (let r = 1; r < gRules.length; r += 1) {
      const langName = cellStr(gRules, r, legacyOffset);
      if (!langName) continue;
      const base = resolvePunctuationRule(langName);
      const aliasCell = cellStr(gRules, r, legacyOffset + 1);
      const aliases = aliasCell ? aliasCell.split(/[,，、]/).map((s) => s.trim()).filter(Boolean) : base.aliases;
      const rawDoubleOpen = cellStr(gRules, r, legacyOffset + 2, true);
      const rawDoubleClose = cellStr(gRules, r, legacyOffset + 3, true);
      const rawSingleOpen = cellStr(gRules, r, legacyOffset + 4, true);
      const rawSingleClose = cellStr(gRules, r, legacyOffset + 5, true);
      const rawTertOpen = hasTertiaryCols ? cellStr(gRules, r, legacyOffset + 6, true) : "";
      const rawTertClose = hasTertiaryCols ? cellStr(gRules, r, legacyOffset + 7, true) : "";
      const rawApo = cellStr(gRules, r, cApostrophe);
      const rawComma = cellStr(gRules, r, cComma);
      const rawPeriodPattern = cPeriodPattern >= 0 ? cellStr(gRules, r, cPeriodPattern) : "";
      const rawExclamPattern = cExclamPattern >= 0 ? cellStr(gRules, r, cExclamPattern) : "";
      const rawSingleCite = cellStr(gRules, r, cSingleCite);
      const pc = cellStr(gRules, r, cPeriodChar);

      const preserveInner = base.preserveInnerQuotes || rawSingleOpen.includes("不要修改") || rawSingleOpen.includes("保持");
      const noAdjDouble = base.noAdjacentDoubleQuotes || rawSingleOpen.includes("挨一起");

      const isEn = base.langCode === "en";
      const isFr = base.langCode === "fr";
      const isIt = base.langCode === "it";
      const isUk = base.langCode === "uk";
      const parsedDoubleOpen = cleanQuoteToken(rawDoubleOpen, base.doubleOpen);
      const parsedDoubleClose = cleanQuoteToken(rawDoubleClose, base.doubleClose);
      const parsedSingleOpen = cleanQuoteToken(rawSingleOpen, base.singleOpen);
      const parsedSingleClose = cleanQuoteToken(rawSingleClose, base.singleClose);
      const parsedTertOpen = cleanQuoteToken(rawTertOpen, base.tertiaryOpen ?? "");
      const parsedTertClose = cleanQuoteToken(rawTertClose, base.tertiaryClose ?? "");
      const parsedPeriodMode = parsePeriodMode(cellStr(gRules, r, cPeriodMode), base.periodMode);
      const parsedApo = /^(无|none|-)$/i.test(rawApo) ? "" : rawApo || base.apostrophe;

      rulesMap.set(langName, {
        ...base,
        langCode: legacyOffset ? cellStr(gRules, r, 0) || base.langCode : base.langCode,
        langName,
        aliases: aliases.includes(langName) ? aliases : [langName, ...aliases],
        doubleOpen: (isIt || isEn) && parsedDoubleOpen === '"' ? "“" : parsedDoubleOpen,
        doubleClose: (isIt || isEn) && parsedDoubleClose === '"' ? "”" : parsedDoubleClose,
        singleOpen:
          isFr && parsedSingleOpen === '"'
            ? "“"
            : (isIt || isEn) && parsedSingleOpen === "'"
              ? "‘"
              : isUk && (parsedSingleOpen === '"' || parsedSingleOpen === "'")
                ? "‘"
                : parsedSingleOpen,
        singleClose:
          isFr && parsedSingleClose === '"'
            ? "”"
            : (isIt || isEn) && parsedSingleClose === "'"
              ? "’"
              : isUk && (parsedSingleClose === '"' || parsedSingleClose === "'")
                ? "’"
                : parsedSingleClose,
        ...(hasTertiaryCols || isUk || isIt || isEn
          ? {
              tertiaryOpen:
                isUk && (parsedTertOpen === "'" || parsedTertOpen === '"' || !hasTertiaryCols)
                  ? "“"
                  : (isIt || isEn) && (parsedTertOpen === '"' || !hasTertiaryCols)
                    ? "“"
                    : parsedTertOpen,
              tertiaryClose:
                isUk && (parsedTertClose === "'" || parsedTertClose === '"' || !hasTertiaryCols)
                  ? "”"
                  : (isIt || isEn) && (parsedTertClose === '"' || !hasTertiaryCols)
                    ? "”"
                    : parsedTertClose,
            }
          : {}),
        apostrophe: (isEn || isFr || isIt || isUk) && parsedApo === "'" ? "’" : parsedApo,
        ellipsis: cellStr(gRules, r, cEllipsis) || base.ellipsis,
        commaInsideQuote: rawComma ? /^(true|1|是|yes)$/i.test(rawComma) : base.commaInsideQuote,
        periodMode:
          (isFr || isIt) && parsedPeriodMode === "outside"
            ? "sentence_inside_phrase_outside"
            : parsedPeriodMode,
        ...(rawPeriodPattern ? { periodQuotePattern: rawPeriodPattern } : {}),
        ...(rawExclamPattern ? { exclamQuestionQuotePattern: rawExclamPattern } : {}),
        bibleCitationMode: parseBibleMode(cellStr(gRules, r, cBibleMode), base.bibleCitationMode),
        singleCitationRowOnly: rawSingleCite ? /^(true|1|是|yes)$/i.test(rawSingleCite) : base.singleCitationRowOnly,
        sentencePeriodChar: sanitizeSentencePeriodChar(pc, base.sentencePeriodChar),
        ...(preserveInner ? { preserveInnerQuotes: true } : {}),
        ...(noAdjDouble ? { noAdjacentDoubleQuotes: true } : {}),
      });
    }
  }

  return { sourceCols, sharedSheets, linksByLang, colsByLang, rules: [...rulesMap.values()] };
}
