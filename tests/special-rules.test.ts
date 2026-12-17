import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { ArticleCatalogEntry, LanguageCatalog, RichSheetGrid } from "../src/catalog/catalog-types";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import {
  extractSpeakerPrefixesFromSpecialGrid,
  parseDigitsLettersGrid,
  parsePerLangSpecialCitationsGrid,
  parseReportFilterMasterGrid,
  parseTaskMasterLinksGrid,
  parseVol4ShortCitationsFromCatalogGrid,
} from "../src/catalog/master-tables-loader";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
  parseSpecialPointsXlsx,
} from "../src/catalog/special-rules";
import { CONFIG_TEMPLATE_SHEET_NAMES, buildConfigTemplateXlsx, parseCloudConfigSheets } from "../src/catalog/config-template";
import { formatQuotedBlockLines } from "../src/engine/punctuation";
import { buildUpdatedDocx } from "../src/docx/docx-writer";
import { packZipEntries } from "../src/docx/zip-codec";
import { runScriptToArticle } from "../src/workflows/script-to-article";
import {
  parseArticleCatalogSheet,
  parseBibleLibrarySheet,
  parseHymnCatalogIndexSheet,
  stripLeadingHymnNumber,
} from "../src/catalog/sheet-parsers";
import {
  precomputeAiExcerptsIntoCatalog,
  repairFlaggedRowsWithAi,
  snapSegmentToVerbatimSource,
} from "../src/ai/excerpt-extractor";
import { detectSilentInternalOmission, findArticleInCatalog } from "../src/engine/text-matcher";
import { extractStyledSegmentsFromRow, parseRichDocx } from "../src/docx/docx-model";
import { gridToScriptDocument, readCsvGrid, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { runReportToArticle } from "../src/workflows/report-to-article";
import {
  exportWorkflowResultToDocx,
  finalizeAndSelfCheckWorkflowResult,
  formatArticleCitation,
  lookupBibleInCatalog,
  lookupGodWordsInCatalog,
} from "../src/workflows/shared-helpers";
import type { WorkflowRunResult } from "../src/workflows/types";

const WORKSPACE_ROOT = path.resolve(__dirname, "..", "..");
const SPECIAL_XLSX_PATH = path.join(WORKSPACE_ROOT, "★各语种特殊点.xlsx");
const SAMPLE_95_PATH = path.join(
  WORKSPACE_ROOT,
  "1剧转文",
  "中英X_台前九_95_追求婚姻美满就能得到幸福吗_20260424_20260312.docx",
);
const SAMPLE_PERS_PATH = path.join(
  WORKSPACE_ROOT,
  "3报道转文",
  "3迫害报道",
  "中英稿-中英X_30_基督徒夫妇惨遭中共残酷迫害_20261003.docx",
);

describe("★各语种特殊点, 34-language typography & master tables", () => {
  it.runIf(fs.existsSync(SPECIAL_XLSX_PATH))(
    "parses the real ★各语种特殊点.xlsx and extracts language-specific flags accurately",
    async () => {
      const bytes = new Uint8Array(fs.readFileSync(SPECIAL_XLSX_PATH));
    const profiles = await parseSpecialPointsXlsx(bytes);

    expect(profiles.length).toBeGreaterThanOrEqual(35);

    const uk = profiles.find((p) => p.langCode === "uk");
    expect(uk).toBeDefined();
    expect(uk?.stripGreenFootnotes).toBe(true);
    expect(uk?.bibleSourceCommentRequired).toBe(true);
    expect(uk?.jehovahNameCommentRequired).toBe(true);

    const th = profiles.find((p) => p.langCode === "th");
    expect(th?.fakeBoldCheckHint).toBe(true);
    expect(th?.bibleSourceCommentRequired).toBe(true);

    const de = profiles.find((p) => p.langCode === "de");
    expect(de?.forbidAutoTruncate).toBe(true);
  });

  it("applies deterministic special cleanups and collects special review comments", () => {
    expect(applyLanguageSpecialCleanup("şţ ŞŢ", "ro")).toBe("șț ȘȚ");
    expect(applyLanguageSpecialCleanup("Le coeur de Tout Puissant", "fr")).toBe(
      "Le cœur de Tout-Puissant",
    );
    expect(applyLanguageSpecialCleanup("标题//副题@第二行", "th", { isTitle: true })).toBe(
      "标题副题第二行",
    );
    expect(applyLanguageSpecialCleanup("คำ   นี้    ดี", "th")).toBe("คำ  นี้  ดี");
    expect(applyLanguageSpecialCleanup("„Testˮ", "sr")).toBe("„Test”");
    expect(applyLanguageSpecialCleanup("ຄຳເວົ້າ.)", "lo")).toBe("ຄຳເວົ້າ).");
    expect(applyLanguageSpecialCleanup("U godini 2021 , ljudi", "hr")).toBe("U godini 2021., ljudi");

    const myComments = collectLanguageSpecialComments("မြန်မာ ◌ စကား-လုံး", "my");
    expect(myComments.length).toBe(2);

    const tlComments = collectLanguageSpecialComments("Hindi ‘di ba?", "tl");
    expect(tlComments.some((c) => c.includes("‘di"))).toBe(true);

    const hrComments = collectLanguageSpecialComments("Tekst.” (Słowo)", "hr");
    expect(hrComments.some((c) => c.includes(".[”’]"))).toBe(true);

    const deComments = collectLanguageSpecialComments("...", "de", { isTruncated: true });
    expect(deComments.some((c) => c.includes("不可自动截取"))).toBe(true);

    const bibleComments = collectLanguageSpecialComments("Jehovah is God", "en", {
      isBible: true,
      fromOnlineBible: true,
    });
    expect(bibleComments.some((c) => c.includes("在线圣经网"))).toBe(true);
    expect(bibleComments.some((c) => c.includes("耶和华"))).toBe(true);
  });

  it("exports Thai DOCX using Angsana New 18pt/16pt/14pt and supports dropEnglishColumn for Korean", async () => {
    const thSpec = getLanguageTypographySpec("泰语");
    expect(thSpec.fontFamily).toBe("Angsana New");
    expect(thSpec.titleHalfPt).toBe(36);
    expect(thSpec.bodyHalfPt).toBe(32);
    expect(thSpec.citationHalfPt).toBe(28);

    expect(getLanguageTypographySpec("法语").fontFamily).toBe("Georgia");
    expect(getLanguageTypographySpec("乌克兰语").fontFamily).toBe("Arial");
    expect(getLanguageTypographySpec("缅甸语").fontFamily).toBe("Myanmar Text");

    if (!fs.existsSync(SAMPLE_95_PATH)) return;
    const sampleDocx = await parseRichDocx(new Uint8Array(fs.readFileSync(SAMPLE_95_PATH)));

    const mockResult: WorkflowRunResult = {
      workflowId: "script-to-article",
      title: "Test Thai",
      langName: "泰语",
      modeLabel: "test",
      isRtl: false,
      sourceDocx: sampleDocx,
      stats: { totalRows: 2, matchedCount: 2, warningCount: 0, missingCount: 0, skippedCount: 0, commentCount: 0 },
      rows: [
        {
          rowIndex: 0,
          semantic: "title",
          status: "matched",
          chinese: "标题",
          english: "Title",
          targetBefore: "",
          targetAfter: "หัวข้อทดสอบ",
          note: "",
        },
        {
          rowIndex: 3,
          semantic: "dialogue",
          status: "matched",
          chinese: "正文",
          english: "Body",
          targetBefore: "",
          targetAfter: "เนื้อหาทดสอบ",
          note: "",
        },
      ],
    };

    const outBytes = await exportWorkflowResultToDocx(mockResult);
    const reparsed = await parseRichDocx(outBytes);
    expect(reparsed.rows[0].cells[2].maxSzHalfPt).toBe(36);
    expect(reparsed.rows[0].cells[2].paragraphs[0].runs[0].font).toBe("Angsana New");
    expect(reparsed.rows[3].cells[2].maxSzHalfPt).toBe(32);

    // Korean dropEnglishColumn -> exports 2 columns (Chinese + Korean)
    const koOut = await exportWorkflowResultToDocx({
      ...mockResult,
      langName: "韩语",
      dropEnglishColumn: true,
    });
    const reparsedKo = await parseRichDocx(koOut);
    expect(reparsedKo.tableColumnCount).toBe(2);
    expect(reparsedKo.rows[0].cells[1].text).toBe("หัวข้อทดสอบ");
  });

  it("parses TaskMaster, Vol4 shortened citations, DigitsLetters, ReportFilterMaster, and 3-tier Bible + fellowship fallback", () => {
    const taskGrid: RichSheetGrid = [
      [
        { text: "语种" },
        { text: "公式" },
        { text: "摘自正则公式（Word）" },
        { text: "正则表达式链接" },
        { text: "标点符号链接" },
        { text: "新版摘自链接" },
        { text: "零散片段/神的交通链接" },
        { text: "h" },
        { text: "圣经库链接" },
        { text: "圣经网链接" },
      ],
      [
        { text: "法语" },
        { text: "" },
        { text: "\\(La Parole" },
        { text: "regex", url: "https://docs.google.com/document/d/abc12345678901234" },
        { text: "punct", url: "https://docs.google.com/document/d/def12345678901234" },
        { text: "资料表", url: "https://docs.google.com/spreadsheets/d/1dZ12HdbB-9WANPZ46cuoJj8qgNdG-J-ze_gGcodnlbM/edit#gid=0" },
        { text: "神的交通.docx", url: "https://docs.google.com/document/d/fellowship1234567890" },
        { text: "" },
        { text: "bible", url: "https://docs.google.com/spreadsheets/d/bib123456789012345" },
        { text: "online", url: "https://www.biblegateway.com" },
      ],
    ];
    const parsedTask = parseTaskMasterLinksGrid(taskGrid);
    expect(parsedTask.fr.articleCatalogSpreadsheetUrl).toContain("1dZ12HdbB");
    expect(parsedTask.fr.fellowshipDocUrl).toContain("fellowship1234567890");

    // Vol 4 short citation attachment
    const entries: ArticleCatalogEntry[] = [
      {
        zhTitle: "第六条　独断专行，不与人交通，并且强制人顺服",
        enTitle: "Item Six: Acting Arbitrarily...",
        targetTitle: "Item Six: Acting Arbitrarily...",
        docUrl: "doc://v4",
        zhSubtitleCite: "——《话・卷四　揭示敌基督・第六条　独断专行》",
        zhBracketCite: "《话・卷四　揭示敌基督・第六条　独断专行》",
        targetCite: "—The Word, Vol. 4. Exposing Antichrists. Item Six: Long Title",
        targetBracketCite: "(The Word, Vol. 4. Exposing Antichrists. Item Six: Long Title)",
      },
    ];
    const vol4Grid: RichSheetGrid = [
      Array.from({ length: 17 }, () => ({ text: "" })),
      (() => {
        const row = Array.from({ length: 17 }, () => ({ text: "" }));
        row[13] = { text: "《话・卷四　揭示敌基督・第六条》" };
        row[15] = { text: "—The Word, Vol. 4. Exposing Antichrists. Item Six" };
        row[16] = { text: "(The Word, Vol. 4. Exposing Antichrists. Item Six)" };
        return row;
      })(),
    ];
    expect(parseVol4ShortCitationsFromCatalogGrid(vol4Grid, entries)).toBe(1);
    expect(entries[0].targetVol4ShortBracketCite).toBe("(The Word, Vol. 4. Exposing Antichrists. Item Six)");

    const spGrid: RichSheetGrid = [
      [{ text: "中文" }, { text: "英文" }, { text: "越南" }, { text: "备注" }],
      [
        { text: "《跟随羔羊唱新歌・X》" },
        { text: "(Follow the Lamb and Sing New Songs, 歌名)." },
        { text: "(歌名, Theo Chiên Con và hát những bài ca mới)." },
        { text: "文章用" },
      ],
    ];
    const spCites = parsePerLangSpecialCitationsGrid(spGrid, "越语");
    expect(spCites[0].scope).toBe("article");

    // Digits table with typo guard (3 -> 2 skipped)
    const digGrid: RichSheetGrid = [
      [{ text: "英文" }, { text: "缅甸" }],
      [{ text: "1" }, { text: "၁" }],
      [{ text: "2" }, { text: "2" }],
      [{ text: "3" }, { text: "2" }],
    ];
    const dMap = parseDigitsLettersGrid(digGrid);
    expect(dMap["1"]).toBe("၁");
    expect(dMap["3"]).toBeUndefined();

    // 3-tier Bible + fellowship fallback + Vol 4 citation format
    const enRule = resolvePunctuationRule("英文");
    const mockCatalog: LanguageCatalog = {
      langName: "英文",
      rule: enRule,
      godSaysText: "Almighty God says:",
      commonFixedTerms: new Map(),
      citations: [],
      specialCitations: spCites,
      articles: entries,
      articleDocsCache: new Map(),
      fellowshipDocsCache: new Map([
        [
          "doc://fellowship",
          [
            {
              chinese: "人在神面前都是受造之物，只有敬畏神远离恶才能蒙拯救。",
              english: "All people are created beings before God; only by fearing God and shunning evil can one be saved.",
              target: "All people are created beings before God; only by fearing God and shunning evil can one be saved.",
            },
          ],
        ],
      ]),
      bibleEntries: [],
      onlineBibleEntries: [
        {
          chapterRef: "Genesis 1:3",
          chinese: "神说：“要有光。”就有了光。",
          english: "And God said, Let there be light: and there was light.",
          targetText: "And God said, Let there be light: and there was light.",
          source: "圣经网",
        },
      ],
      idioms: [],
      hymns: [],
      lordsPrayer: [],
      rosterEntries: [],
    };

    expect(formatArticleCitation("《话・卷四　揭示敌基督・第六条　独断专行》", "god_words", mockCatalog, enRule, false)).toBe(
      "(The Word, Vol. 4. Exposing Antichrists. Item Six)",
    );

    const fellowHit = lookupGodWordsInCatalog(
      "全能神说：“只有敬畏神远离恶才能蒙拯救。”",
      "Almighty God says: “only by fearing God and shunning evil can one be saved.”",
      mockCatalog,
      enRule,
    );
    expect(fellowHit.found).toBe(true);
    expect(fellowHit.note).toContain("零散片段/神的交通");

    const bibleFallback = lookupBibleInCatalog("创世记1:3 神说要有光", "Genesis 1:3 Let there be light", mockCatalog);
    expect(bibleFallback.found).toBe(true);
    expect(bibleFallback.fromOnlineBible).toBe(true);
    expect(bibleFallback.comment).toContain("圣经网");

    // Report filter master parser & proxy voice replacement
    const reportMasterGrid: RichSheetGrid = [
      [
        { text: "语种" },
        { text: "教会名" },
        { text: "特殊" },
        { text: "主播导语" },
        { text: "主播结语" },
        { text: "迫害类" },
        { text: "阴性单数-女" },
        { text: "阳性单数-男" },
        { text: "1姊妹" },
        { text: "1弟兄" },
        { text: "多人" },
      ],
      [
        { text: "西语" },
        { text: "La Iglesia" },
        { text: "" },
        { text: "Introducción" },
        { text: "Comentarios finales" },
        { text: "Información sobre los perpetradores" },
        { text: "Presentadora" },
        { text: "Presentador" },
        { text: "Para proteger la seguridad de la entrevistada, su testimonio será relatado por una cristiana en el extranjero" },
        { text: "Para proteger la seguridad del entrevistado, su testimonio será relatado por un cristiano en el extranjero" },
        { text: "Para proteger la seguridad de los entrevistados, sus testimonios serán relatados por cristianos en el extranjero" },
      ],
    ];
    const presets = parseReportFilterMasterGrid(reportMasterGrid);
    expect(presets[0].hostFemale).toBe("Presentadora:");
    expect(presets[0].proxyStatementMale).toContain("un cristiano en el extranjero");

    if (!fs.existsSync(SAMPLE_PERS_PATH)) return;
    const persDocxBytes = new Uint8Array(fs.readFileSync(SAMPLE_PERS_PATH));
    return parseRichDocx(persDocxBytes).then((doc) => {
      const csvDoc = gridToScriptDocument(
        "s.csv",
        readCsvGrid(
          "Line,In Time,Out Time,Character,Chinese,English,Target Language\n" +
            "1,,,Host,为了保护受访人的安全，我们采用海外基督徒代讲的方式。,To protect the safety...,Placeholder",
        ),
      );
      const res = runReportToArticle({
        reportKind: "persecution",
        langName: "西语",
        rule: resolvePunctuationRule("西语"),
        hostGender: "female",
        proxyVoiceMode: "plural",
        zhEnDocx: doc,
        scriptDoc: csvDoc,
        speakerPresets: presets,
      });
      const proxyRow = res.rows.find((r) => r.chinese.includes("为了保护受访人的安全"));
      expect(proxyRow?.targetAfter).toContain("cristianos en el extranjero");
    });
  });

  it("auto-detects per-language article catalog columns including Vietnamese I/L/M/N layout", async () => {
    if (fs.existsSync(SAMPLE_95_PATH)) {
      const dummy = await parseRichDocx(new Uint8Array(fs.readFileSync(SAMPLE_95_PATH)));
      expect(dummy.rows.length).toBeGreaterThan(0);
    }

    // Simulate Vietnamese 《话在肉身显现》 tab layout (A: dash ZH, B: bracket ZH, E: VI full title, I: 网页版 URL, L: 破折号版, M: from 版, N: 括号版)
    const makeRow = (vals: Record<number, { text: string; url?: string }>) =>
      Array.from({ length: 14 }, (_, c) => vals[c] ?? { text: "" });

    const viGrid: RichSheetGrid = [
      makeRow({
        0: { text: "单独一行摘自" },
        1: { text: "中文括号版摘自" },
        4: { text: "越南标题（完整）" },
        8: { text: "网页版" },
        11: { text: "破折号版（视频朗诵用+书籍用）" },
        12: { text: "from 版（视频用）" },
        13: { text: "括号版（文章用）" },
      }),
      makeRow({
        0: { text: "——《话・卷一　神的显现与作工・内容简介》" },
        1: { text: "《话・卷一　神的显现与作工・内容简介》" },
        4: { text: "Lời giới thiệu" },
        8: { text: "doc", url: "https://docs.google.com/document/d/viIntro1234567890" },
        11: { text: "– Lời giới thiệu, Lời, Quyển 1" },
        12: { text: "Trích từ: Lời giới thiệu, Lời, Quyển 1" },
        13: { text: "(Lời giới thiệu, Lời, Quyển 1)" },
      }),
      makeRow({
        0: { text: "——《话・卷一　神的显现与作工・第一篇》" },
        1: { text: "《话・卷一　神的显现与作工・第一篇》" },
        4: { text: "Chương 1" },
        8: { text: "doc", url: "https://docs.google.com/document/d/viCh1_1234567890" },
        11: { text: "– Chương 1, Lời, Quyển 1" },
        12: { text: "Trích từ: Chương 1, Lời, Quyển 1" },
        13: { text: "(Chương 1, Lời, Quyển 1)" },
      }),
    ];

    const parsed = parseArticleCatalogSheet(viGrid);
    expect(parsed).toHaveLength(2);
    expect(parsed[0].docUrl).toBe("https://docs.google.com/document/d/viIntro1234567890");
    expect(parsed[0].targetTitle).toBe("Lời giới thiệu");
    expect(parsed[0].targetCite).toBe("– Lời giới thiệu, Lời, Quyển 1");
    expect(parsed[0].targetSubtitleBandCite).toBe("Trích từ: Lời giới thiệu, Lời, Quyển 1");
    expect(parsed[0].targetBracketCite).toBe("(Lời giới thiệu, Lời, Quyển 1)");
    expect(parsed[1].zhTitle).toBe("第一篇");
    expect(parseBibleLibrarySheet([])).toEqual([]);
  });

  it("round-trips CloudConfig template xlsx and parses O/P/Q/R/S Vol4 + 神话诗歌 & 《教会诗歌》 sheets", async () => {
    // 1. Roundtrip buildConfigTemplateXlsx -> readXlsxAllSheets -> parseCloudConfigSheets
    const templateBytes = buildConfigTemplateXlsx({
      sharedSheets: {
        overviewMatrixUrl: "",
        taskMasterUrl: "https://docs.google.com/spreadsheets/d/taskMaster1234567890",
        reportFilterMasterUrl: "https://docs.google.com/spreadsheets/d/reportMaster1234567890",
        commonTermsUrl: "https://docs.google.com/spreadsheets/d/commonTerms1234567890",
        commonTermsHeaderRow: 1,
        commonTermsZhCol: "A",
        commonTermsEnCol: "B",
        commonTermsNoteCol: "C",
        wordCitationsUrl: "",
        wordCitationsHeaderRow: 2,
        wordCitationsZhDashCol: "A",
        wordCitationsZhBandCol: "B",
        wordCitationsEnReadCol: "C",
        wordCitationsEnBandCol: "D",
        hymnCitationsUrl: "",
        hymnCitationsHeaderRow: 1,
        hymnCitationsZhCol: "A",
        hymnCitationsEnCol: "B",
        lordsPrayerUrl: "",
        lordsPrayerHeaderRow: 1,
        lordsPrayerZhCol: "A",
        lordsPrayerEnCol: "B",
        rosterUrl: "",
        rosterHeaderRow: 2,
        rosterZhCol: "C",
        rosterEnCol: "D",
        rosterEpisodeCol: "F",
      },
      linksByLang: {
        越南语: {
          langName: "越南语",
          articleCatalogUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=111",
          specialCitationsUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=222",
          bibleSheetUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=333",
          wordHymnDirUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=444",
          churchHymnDirUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=555",
          idiomSheetUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=666",
          onlineBibleBackupUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=777",
          catholicBibleUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=888",
          digitsSheetUrl: "https://docs.google.com/spreadsheets/d/viBook1234567890/edit#gid=999",
          punctuationDocUrl: "",
          commonTermsUrl: "",
          godSaysUrl: "",
          hymnSheetUrl: "",
          lordsPrayerUrl: "",
          rosterSheetUrl: "",
          fellowshipDocUrl: "https://docs.google.com/document/d/viFellowship1234567890",
        },
      },
      colsByLang: {
        越南语: {
          catalogHeaderRow: 1,
          catalogZhBracketCol: "B",
          catalogZhLineCol: "A",
          catalogZhTitleCol: "",
          catalogEnTitleCol: "",
          catalogTargetTitleCol: "E",
          catalogDocLinkCol: "I",
          catalogTargetCiteCol: "L",
          catalogTargetBracketCiteCol: "N",
          catalogTargetSubtitleBandCiteCol: "M",
          catalogTargetVol4ShortCiteCol: "R",
          catalogTargetVol4ShortBracketCiteCol: "S",
          catalogTargetHymnCiteCol: "O",
          manuscriptZhColIndex: 1,
          manuscriptEnColIndex: 2,
          manuscriptTargetColIndex: 3,
          bibleHeaderRow: 1,
          bibleChapterCol: "C",
          bibleZhCol: "D",
          bibleEnCol: "E",
          bibleTargetCol: "F",
          bibleSourceCol: "G",
          idiomHeaderRow: 1,
          idiomZhCol: "F",
          idiomEn1Col: "G",
          idiomEn2Col: "I",
          idiomTargetCol: "J",
          hymnHeaderRow: 1,
          hymnZhCol: "B",
          hymnEnCol: "C",
          hymnTargetCol: "D",
          hymnDocLinkCol: "F",
          churchHymnHeaderRow: 2,
          churchHymnZhCol: "D",
          churchHymnEnCol: "E",
          churchHymnTargetCol: "F",
          churchHymnDocLinkCol: "K",
          specialHeaderRow: 1,
          specialZhCol: "A",
          specialEnCol: "B",
          specialTargetCol: "C",
          specialNoteCol: "D",
        },
      },
    });

    const tabs = await readXlsxAllSheets(templateBytes);
    const gridMap = new Map<string, RichSheetGrid>(
      tabs.map((t) => [t.name, t.rows.map((row) => row.map((text) => ({ text })))]),
    );
    const parsedCfg = parseCloudConfigSheets(gridMap);
    expect(parsedCfg.sharedSheets.taskMasterUrl).toContain("taskMaster1234567890");
    expect(parsedCfg.sharedSheets.reportFilterMasterUrl).toContain("reportMaster1234567890");
    expect(parsedCfg.linksByLang["示例-越南语(自动忽略)"]).toBeUndefined();
    expect(parsedCfg.linksByLang["越南语"]?.specialCitationsUrl).toContain("#gid=222");
    expect(parsedCfg.linksByLang["越南语"]?.bibleSheetUrl).toContain("#gid=333");
    expect(parsedCfg.linksByLang["越南语"]?.wordHymnDirUrl).toContain("#gid=444");
    expect(parsedCfg.linksByLang["越南语"]?.churchHymnDirUrl).toContain("#gid=555");
    expect(parsedCfg.linksByLang["越南语"]?.onlineBibleBackupUrl).toContain("#gid=777");
    expect(parsedCfg.linksByLang["越南语"]?.fellowshipDocUrl).toContain("viFellowship1234567890");
    expect(parsedCfg.colsByLang["越南语"]?.catalogDocLinkCol).toBe("I");
    expect(parsedCfg.colsByLang["越南语"]?.catalogTargetVol4ShortCiteCol).toBe("R");
    expect(parsedCfg.colsByLang["越南语"]?.catalogTargetVol4ShortBracketCiteCol).toBe("S");
    expect(parsedCfg.colsByLang["越南语"]?.catalogTargetHymnCiteCol).toBe("O");
    expect(parsedCfg.colsByLang["越南语"]?.bibleChapterCol).toBe("C");
    expect(parsedCfg.colsByLang["越南语"]?.bibleTargetCol).toBe("F");
    expect(parsedCfg.colsByLang["越南语"]?.hymnDocLinkCol).toBe("F");
    expect(parsedCfg.colsByLang["越南语"]?.churchHymnHeaderRow).toBe(2);
    expect(parsedCfg.colsByLang["越南语"]?.churchHymnZhCol).toBe("D");
    expect(parsedCfg.colsByLang["越南语"]?.churchHymnDocLinkCol).toBe("K");

    // 2. Full Vietnamese 摘自汇总 O/P/Q/R/S Vol4 layout
    const makeWideRow = (vals: Record<number, { text: string; url?: string }>) =>
      Array.from({ length: 20 }, (_, c) => vals[c] ?? { text: "" });
    const viWideGrid: RichSheetGrid = [
      makeWideRow({
        0: { text: "单独一行摘自" },
        1: { text: "中文括号版摘自" },
        4: { text: "越南标题（完整）" },
        8: { text: "网页版" },
        11: { text: "破折号版（视频朗诵用+书籍用）" },
        12: { text: "from 版（仅字幕带用）" },
        13: { text: "括号版（文章用）" },
        14: { text: "诗歌摘自" },
        15: { text: "卷四摘自同步公式用" },
        16: { text: "卷四摘自导公式用" },
        17: { text: "揭示敌基督-破折号版" },
        18: { text: "揭示敌基督-括号版" },
      }),
      makeWideRow({
        0: { text: "——《话・卷四　揭示敌基督・第六条　做事诡异，独断专行，从不与人交通，并且强制人顺服》" },
        1: { text: "《话・卷四　揭示敌基督・第六条　做事诡异，独断专行，从不与人交通，并且强制人顺服》" },
        4: { text: "Mục 6. Họ làm việc theo cách quỷ dị..." },
        8: { text: "doc", url: "https://docs.google.com/document/d/viVol4Item6" },
        11: { text: "– Mục 6 dài, Lời, Quyển 4" },
        13: { text: "(Mục 6 dài, Lời, Quyển 4)" },
        14: { text: "Trích từ: Lời, Quyển 4, Mục 6" },
        15: { text: "《话・卷四　揭示敌基督・第六条》" },
        16: { text: "——《话・卷四　揭示敌基督・第六条》" },
        17: { text: "– Lời, Quyển 4 – Mục 6" },
        18: { text: "(Lời, Quyển 4, Mục 6)" },
      }),
    ];

    const wideEntries = parseArticleCatalogSheet(viWideGrid);
    expect(wideEntries).toHaveLength(1);
    expect(wideEntries[0].targetHymnCite).toBe("Trích từ: Lời, Quyển 4, Mục 6");
    expect(wideEntries[0].targetVol4ShortCite).toBe("– Lời, Quyển 4 – Mục 6");
    expect(wideEntries[0].targetVol4ShortBracketCite).toBe("(Lời, Quyển 4, Mục 6)");
    expect(parseVol4ShortCitationsFromCatalogGrid(viWideGrid, wideEntries)).toBe(1);

    // 3. 神话诗歌 (B/C/D/F) and 《教会诗歌》 (D/E/F + D1 collection link)
    expect(stripLeadingHymnNumber("8 Đức Chúa Trời Toàn Năng")).toBe("Đức Chúa Trời Toàn Năng");
    const wordHymnGrid: RichSheetGrid = [
      [{ text: "导航" }, { text: "中文题目" }, { text: "英文题目" }, { text: "越语题目" }, { text: "定稿" }, { text: "云端链接" }],
      [
        { text: "8" },
        { text: "全能神作王了" },
        { text: "8 Almighty God Reigns as King" },
        { text: "8 Đức Chúa Trời Toàn Năng trị vì như một vị Vua" },
        { text: "翻译稿" },
        { text: "doc", url: "https://docs.google.com/document/d/wordHymn8" },
      ],
    ];
    const parsedWordHymn = parseHymnCatalogIndexSheet(wordHymnGrid);
    expect(parsedWordHymn.hymns).toHaveLength(1);
    expect(parsedWordHymn.hymns[0].enTitle).toBe("Almighty God Reigns as King");
    expect(parsedWordHymn.hymns[0].targetTitle).toBe("Đức Chúa Trời Toàn Năng trị vì như một vị Vua");
    expect(parsedWordHymn.hymns[0].docUrl).toBe("https://docs.google.com/document/d/wordHymn8");

    const churchHymnGrid: RichSheetGrid = [
      [
        { text: "" },
        { text: "" },
        { text: "" },
        { text: "越南语三语定稿分行稿链接", url: "https://docs.google.com/document/d/churchCollectionDoc" },
        { text: "" },
        { text: "" },
      ],
      [{ text: "" }, { text: "分类" }, { text: "导航" }, { text: "中文题目" }, { text: "英文题目" }, { text: "越语题目" }],
      [
        { text: "20210503发" },
        { text: "一、见证神显现作工" },
        { text: "1" },
        { text: "人子降临在地上" },
        { text: "1 The Son of Man Comes Down to Earth" },
        { text: "1 Con người giáng thế" },
      ],
    ];
    const parsedChurchHymn = parseHymnCatalogIndexSheet(churchHymnGrid);
    expect(parsedChurchHymn.collectionDocUrl).toBe("https://docs.google.com/document/d/churchCollectionDoc");
    expect(parsedChurchHymn.hymns).toHaveLength(1);
    expect(parsedChurchHymn.hymns[0].zhTitle).toBe("人子降临在地上");
    expect(parsedChurchHymn.hymns[0].targetTitle).toBe("Con người giáng thế");

    // 4. 基督教圣经 7-column layout (A=中文目录, B=英文目录, C=章节, D=中文经文内容, E=英文经文内容, F=越南语..., G=备注)
    // even when DEFAULT_LANG_SHEET_COLS is passed via CloudCatalogLoader
    const viBibleGrid: RichSheetGrid = [
      [
        { text: "中文目录" },
        { text: "英文目录" },
        { text: "章节" },
        { text: "中文经文内容" },
        { text: "英文经文内容" },
        { text: "越南语（无版权，优先用圣经库，找不到时，用在线圣经）" },
        { text: "备注" },
      ],
      [{ text: "旧约" }, { text: "" }, { text: "" }, { text: "" }, { text: "" }, { text: "" }, { text: "" }],
      [
        { text: "创世记" },
        { text: "Genesis" },
        { text: "Genesis 1:3–5" },
        { text: "神说：“要有光。”就有了光。" },
        { text: "And God said, Let there be light: and there was light." },
        { text: "“Đức Chúa Trời phán rằng: Phải có sự sáng; thì có sự sáng.” (Sách sáng thế 1:3-5)." },
        { text: "修改原因：之前版本用词太老旧" },
      ],
    ];
    // Unconfigured (undefined) -> auto-detects C/D/E/F/G; Configured (parsedCfg.colsByLang["越南语"]) -> strictly reads user-specified C/D/E/F/G
    const parsedViBibleAuto = parseBibleLibrarySheet(viBibleGrid);
    expect(parsedViBibleAuto).toHaveLength(1);
    expect(parsedViBibleAuto[0].chapterRef).toBe("Genesis 1:3–5");

    const parsedViBible = parseBibleLibrarySheet(viBibleGrid, parsedCfg.colsByLang["越南语"]);
    expect(parsedViBible).toHaveLength(1);
    expect(parsedViBible[0].chapterRef).toBe("Genesis 1:3–5");
    expect(parsedViBible[0].chinese).toBe("神说：“要有光。”就有了光。");
    expect(parsedViBible[0].targetText).toContain("Đức Chúa Trời phán rằng");
    expect(parsedViBible[0].source).toContain("修改原因");

    // 5. 特殊摘自 rows 34–55 (朗诵 dash citations + 《跟随羔羊唱新歌・歌名》 substitution + speaker prefixes)
    const viSpecialFullGrid: RichSheetGrid = [
      [{ text: "中文" }, { text: "英文" }, { text: "越南" }, { text: "备注" }],
      [
        { text: "《跟随羔羊唱新歌・X》" },
        { text: "(Follow the Lamb and Sing New Songs, 歌名)." },
        { text: "(歌名, Theo Chiên Con và hát những bài ca mới)" },
        { text: "文章用" },
      ],
      [
        { text: "——《跟随羔羊唱新歌》" },
        { text: "—Follow the Lamb and Sing New Songs" },
        { text: "– Theo Chiên Con và hát những bài ca mới" },
        { text: "朗诵" },
      ],
      [
        { text: "——《跟随羔羊唱新歌・歌名》" },
        { text: "—Follow the Lamb and Sing New Songs, 歌名" },
        { text: "– 歌名, Theo Chiên Con và hát những bài ca mới" },
        { text: "朗诵" },
      ],
      [{ text: "全能神说：" }, { text: "Almighty God says," }, { text: "Đức Chúa Trời Toàn Năng phán:" }, { text: "" }],
      [{ text: "主耶稣说：" }, { text: "The Lord Jesus says," }, { text: "Đức Chúa Jêsus phán:" }, { text: "" }],
      [{ text: "圣经上说：" }, { text: "The Bible says," }, { text: "Kinh Thánh có nói:" }, { text: "" }],
      [{ text: "耶和华说：" }, { text: "Jehovah said:" }, { text: "" }, { text: "" }],
      [
        { text: "正如全能神说：" },
        { text: "Just as Almighty God says," },
        { text: "Đúng như Đức Chúa Trời Toàn Năng phán:" },
        { text: "" },
      ],
    ];
    const viSpCites = parsePerLangSpecialCitationsGrid(viSpecialFullGrid, "越南语");
    expect(viSpCites).toHaveLength(3);
    expect(viSpCites[1].scope).toBe("dash");

    const viPrefixes = extractSpeakerPrefixesFromSpecialGrid(viSpecialFullGrid, "越南语");
    expect(viPrefixes.godSaysText).toBe("Đức Chúa Trời Toàn Năng phán:");
    expect(viPrefixes.fixedTerms.get("主耶稣说：")).toBe("Đức Chúa Jêsus phán:");
    expect(viPrefixes.fixedTerms.get("圣经上说：")).toBe("Kinh Thánh có nói:");
    expect(viPrefixes.fixedTerms.get("正如全能神说：")).toBe("Đúng như Đức Chúa Trời Toàn Năng phán:");
    expect(viPrefixes.fixedTerms.has("耶和华说：")).toBe(false);

    const viRule = resolvePunctuationRule("越南语");
    const viCat: LanguageCatalog = {
      langName: "越南语",
      rule: viRule,
      godSaysText: viPrefixes.godSaysText,
      commonFixedTerms: viPrefixes.fixedTerms,
      citations: [],
      specialCitations: viSpCites,
      articles: wideEntries,
      articleDocsCache: new Map(),
      bibleEntries: parsedViBible,
      idioms: [],
      hymns: parsedChurchHymn.hymns,
      lordsPrayer: [],
      rosterEntries: [],
    };
    expect(
      formatArticleCitation("——《跟随羔羊唱新歌・人子降临在地上》", "citation", viCat, viRule, true),
    ).toBe("– Con người giáng thế, Theo Chiên Con và hát những bài ca mới");
    expect(
      formatArticleCitation("《跟随羔羊唱新歌・人子降临在地上》", "god_words", viCat, viRule, false),
    ).toBe("(Con người giáng thế, Theo Chiên Con và hát những bài ca mới)");
    expect(
      formatArticleCitation("——摘自《话・卷四　揭示敌基督・第六条》", "citation", viCat, viRule, true),
    ).toBe("– Trích từ: Lời, Quyển 4, Mục 6");

    // 6. Verify DEFAULT_LANG_SHEET_COLS never clobbers Vietnamese I/L/N auto-detected columns or Col D non-Chinese text,
    // AND lookupGodWordsInCatalog slices exact sentence range from a multi-sentence .DOCX cell
    const viVol6Grid: RichSheetGrid = [
      Object.assign(Array.from({ length: 15 }, () => ({ text: "" })), {
        0: { text: "Lời xuất hiện trong xác thịt" },
        1: { text: "中文括号版摘自" },
        3: { text: "断行版" },
        8: { text: "网页版" },
        11: { text: "破折号版（视频朗诵用+书籍用）" },
        12: { text: "from 版（仅字幕带用）" },
        13: { text: "括号版（文章用）" },
      }),
      Object.assign(Array.from({ length: 15 }, () => ({ text: "" })), {
        0: { text: "——《话・卷六　关于追求真理・怎样追求真理（十）》" },
        1: { text: "《话・卷六　关于追求真理・怎样追求真理（十）》" },
        3: { text: "Làm thế nào để mưu cầu lẽ thật (10)" },
        8: { text: "https://docs.google.com/document/d/vol6_10_docx/edit" },
        11: { text: "– Làm thế nào để mưu cầu lẽ thật (10), Lời, Quyển 6" },
        13: { text: "(Làm thế nào để mưu cầu lẽ thật (10), Lời, Quyển 6)" },
      }),
      Object.assign(Array.from({ length: 15 }, () => ({ text: "" })), {
        0: { text: "——《话・卷六　关于追求真理・怎样追求真理（十一）》" },
        1: { text: "《话・卷六　关于追求真理・怎样追求真理（十一）》" },
        3: { text: "Làm thế nào để mưu cầu lẽ thật (11)" },
        8: { text: "https://docs.google.com/document/d/vol6_11_docx/edit" },
        11: { text: "– Làm thế nào để mưu cầu lẽ thật (11), Lời, Quyển 6" },
        13: { text: "(Làm thế nào để mưu cầu lẽ thật (11), Lời, Quyển 6)" },
      }),
    ];
    const parsedVol6Auto = parseArticleCatalogSheet(viVol6Grid);
    expect(parsedVol6Auto[0].zhTitle).toBe("怎样追求真理（十）");

    const parsedVol6 = parseArticleCatalogSheet(viVol6Grid, parsedCfg.colsByLang["越南语"]);
    expect(parsedVol6[0].zhTitle).toBe("怎样追求真理（十）");
    expect(parsedVol6[0].docUrl).toBe("https://docs.google.com/document/d/vol6_10_docx/edit");
    expect(parsedVol6[0].targetBracketCite).toBe("(Làm thế nào để mưu cầu lẽ thật (10), Lời, Quyển 6)");
    expect(findArticleInCatalog(parsedVol6, "《话・卷六　关于追求真理・怎样追求真理（十）》")?.docUrl).toBe(
      "https://docs.google.com/document/d/vol6_10_docx/edit",
    );

    viCat.articles = parsedVol6;
    viCat.articleDocsCache.set("https://docs.google.com/document/d/vol6_10_docx/edit", [
      {
        chinese:
          "第一句铺垫的话。还有一些人信神以后接受了本分，但为了维持婚姻美满严重耽误本分。他们只求家庭安逸。最后一句总结的话。",
        english:
          "First intro sentence. There are even some people who, after they’ve come to believe in God, accept their duty, but compromise their duty. They only seek comfort at home. Final concluding sentence.",
        target:
          "Câu mở đầu thứ nhất. Lại có một số người sau khi tin Đức Chúa Trời đã nhận bổn phận, nhưng vì duy trì hôn nhân mà làm chậm trễ bổn phận. Họ chỉ cầu sự an nhàn gia đình. Câu kết luận cuối cùng.",
      },
    ]);

    const subQuoteHit = lookupGodWordsInCatalog(
      "神说：“还有一些人信神以后接受了本分，但为了维持婚姻美满严重耽误本分。他们只求家庭安逸。”",
      "God says: “There are even some people who, after they’ve come to believe in God, accept their duty, but compromise their duty. They only seek comfort at home.”",
      viCat,
      viRule,
    );
    expect(subQuoteHit.found).toBe(true);
    expect(subQuoteHit.targetText).toBe(
      "Lại có một số người sau khi tin Đức Chúa Trời đã nhận bổn phận, nhưng vì duy trì hôn nhân mà làm chậm trễ bổn phận. Họ chỉ cầu sự an nhàn gia đình.",
    );

    // 7. Row 6 scenario (with parenthetical "(Thưa, phải.)" + Gemini AI verbatim excerpt extractor & hallucination guard)
    const row6FullZh =
      "什么最重要？每一个传福音的人，尤其是负责重要岗位的人，在神眼中都有重要的角色。你担任着扩展福音工作的重要角色，你不经神许可擅自逃离岗位做了逃兵，这是最严重的过犯，这是不是属于背叛神的行为？（是。）那按你们的观点，神应该怎么对待这些逃兵？";
    const row6FullEn =
      "What is most important? Every person who spreads the gospel, especially those in charge of important posts, has an important role in God’s eyes. If you play an important part in spreading the gospel work and leave your post without God’s permission, playing the deserter, there is no greater transgression. Does it not count as an act of betrayal against God? (Yes.) So, in your view, how should God treat such deserters?";
    const row6FullVi =
      "điều gì quan trọng nhất? Mỗi một người rao truyền phúc âm, nhất là những người phụ trách những vị trí quan trọng, đều có một vai trò quan trọng trong mắt Đức Chúa Trời. Nếu ngươi đóng vai trò quan trọng trong việc rao truyền phúc âm mà lại rời bỏ vị trí của mình khi chưa có sự cho phép của Đức Chúa Trời và làm kẻ đào ngũ, thì đây chính là vi phạm nghiêm trọng nhất. Chẳng phải nó bị coi là hành vi phản bội Đức Chúa Trời sao? (Thưa, phải.) Vậy, theo quan điểm của các người, Đức Chúa Trời nên đối xử với những kẻ đào ngũ như thế nào?";
    const expectedExactVi =
      "Nếu ngươi đóng vai trò quan trọng trong việc rao truyền phúc âm mà lại rời bỏ vị trí của mình khi chưa có sự cho phép của Đức Chúa Trời và làm kẻ đào ngũ, thì đây chính là vi phạm nghiêm trọng nhất. Chẳng phải nó bị coi là hành vi phản bội Đức Chúa Trời sao?";

    // Verbatim guard rejects non-substring hallucinations
    expect(snapSegmentToVerbatimSource("Câu tự bịa không có trong nguyên bản.", row6FullVi)).toBeNull();
    expect(snapSegmentToVerbatimSource(expectedExactVi, row6FullVi)).toBe(expectedExactVi);

    viCat.articleDocsCache.set("https://docs.google.com/document/d/vol3_gospel/edit", [
      { chinese: row6FullZh, english: row6FullEn, target: row6FullVi },
    ]);

    const quotedRow6Zh =
      "你担任着扩展福音工作的重要角色，你不经神许可擅自逃离岗位做了逃兵，这是最严重的过犯，这是不是属于背叛神的行为？";
    const quotedRow6En =
      "If you play an important part in spreading the gospel work and leave your post without God’s permission, playing the deserter, there is no greater transgression. Does it not count as an act of betrayal against God?";

    // Deterministic fallback (no AI key) already excludes "(Thưa, phải.)" and surrounding sentences
    const detRow6 = lookupGodWordsInCatalog(quotedRow6Zh, quotedRow6En, viCat, viRule);
    expect(detRow6.targetText).toBe(expectedExactVi);

    // Gemini AI batch extraction + 100% verbatim check marks clean contiguous quote as exact (isTruncatedOrModified = false)
    const aiCount = await precomputeAiExcerptsIntoCatalog(
      [{ zh: quotedRow6Zh, en: quotedRow6En }],
      viCat,
      viRule,
      {
        enabled: true,
        hasKeys: true,
        model: "gemini-3.8-flash",
        runner: async <T>() =>
          ({
            items: [{ id: "q_1", segments: [expectedExactVi], hasSubjectModification: false }],
          }) as unknown as T,
      },
    );
    expect(aiCount).toBe(1);
    const aiRow6 = lookupGodWordsInCatalog(quotedRow6Zh, quotedRow6En, viCat, viRule);
    expect(aiRow6.targetText).toBe(expectedExactVi);
    expect(aiRow6.isTruncatedOrModified).toBe(false);
    expect(aiRow6.note).toContain("Gemini AI");

    // 8. Sentence-start conjunction snap ("ngươi đóng..." -> "Nếu ngươi đóng...") + [a] footnote strip + mid-quote …… split
    expect(
      snapSegmentToVerbatimSource(
        "ngươi đóng vai trò quan trọng trong việc rao truyền phúc âm mà lại rời bỏ vị trí của mình khi chưa có sự cho phép của Đức Chúa Trời và làm kẻ đào ngũ, thì đây chính là vi phạm nghiêm trọng nhất.",
        row6FullVi,
        { startsNewSentence: true },
      )?.startsWith("Nếu ngươi đóng vai trò"),
    ).toBe(true);

    viCat.articleDocsCache.set("https://docs.google.com/document/d/vol6_11_docx/edit", [
      {
        chinese: "第一段话这是错误的。[a]中间省略不引用的句子。对于婚姻而言，这是你应该明白的。",
        english: "First part this is wrong. Middle omitted sentence. As for marriage, this is what you should understand.",
        target: "Đoạn đầu đây là sai lầm.[a] Câu ở giữa bị lược bỏ. Đối với hôn nhân mà nói, đây là điều ngươi nên hiểu.",
      },
    ]);
    const midEllipsisHit = lookupGodWordsInCatalog(
      "全能神说：“第一段话这是错误的。……对于婚姻而言，这是你应该明白的。”",
      "Almighty God says: “First part this is wrong. … As for marriage, this is what you should understand.”",
      viCat,
      viRule,
    );
    expect(midEllipsisHit.found).toBe(true);
    expect(midEllipsisHit.targetText).toBe(
      "Đoạn đầu đây là sai lầm. (…) Đối với hôn nhân mà nói, đây là điều ngươi nên hiểu.",
    );

    // 9. Self-check & auto-heal engine (cross-run ")..", ".”" -> "”.", "[a]", unbalanced quotes & lowercase quote start)
    const selfChecked = finalizeAndSelfCheckWorkflowResult(
      {
        workflowId: "script-to-article",
        title: "self-check",
        langName: "越南语",
        modeLabel: "test",
        isRtl: false,
        stats: { totalRows: 2, matchedCount: 2, warningCount: 0, missingCount: 0, skippedCount: 0, commentCount: 0 },
        rows: [
          {
            rowIndex: 0,
            semantic: "mixed_god_words",
            status: "matched",
            chinese: "神说：“这是对的。”《话・卷一》后文。",
            english: "God says: “This is right.” (The Word, Vol. 1). Next.",
            targetBefore: "",
            targetAfter: "",
            targetRuns: [
              { text: "Đức Chúa Trời phán: “", color: "0000FF", bold: false, szHalfPt: 24 },
              { text: "Điều này đúng[b].", color: "0000FF", bold: true, szHalfPt: 24 },
              { text: "” ", color: "0000FF", bold: false, szHalfPt: 24 },
              { text: "(Lời, Quyển 1).", color: "0000FF", bold: false, szHalfPt: 21 },
              { text: ". Tiếp theo.", bold: false, szHalfPt: 24 },
            ],
            note: "ok",
          },
          {
            rowIndex: 1,
            semantic: "mixed_god_words",
            status: "matched",
            chinese: "神说：“你担任重要角色。”",
            english: "God says: “If you play an important role.”",
            targetBefore: "",
            targetAfter: "Đức Chúa Trời phán: “ngươi đóng vai trò.",
            note: "ok",
          },
        ],
      },
      viRule,
    );
    // Verify trailing period after closing quote `hướng đến”.` is preserved when slicing hymn stanza from prose
    expect(
      snapSegmentToVerbatimSource(
        "Tình yêu của Đức Chúa Trời quá đỗi lớn lao, cũng là điều mà con người nên mưu cầu và hướng đến",
        "Khi ngày đó đến, có người nói: “Tình yêu của Đức Chúa Trời quá đỗi lớn lao, cũng là điều mà con người nên mưu cầu và hướng đến”.",
      ),
    ).toBe("Tình yêu của Đức Chúa Trời quá đỗi lớn lao, cũng là điều mà con người nên mưu cầu và hướng đến.");

    expect(selfChecked.rows[0].targetAfter).toBe(
      "Đức Chúa Trời phán: “Điều này đúng” (Lời, Quyển 1). Tiếp theo.",
    );
    expect(selfChecked.rows[0].targetRuns?.[3]?.text).toBe("(Lời, Quyển 1)");
    expect(selfChecked.rows[1].status).toBe("warning");
    expect(selfChecked.rows[1].comment).toContain("双引号数量不闭合");
    expect(selfChecked.rows[1].comment).toContain("小写字母");

    // 10. Silent internal omission detection & AI repair for unbalanced hymn quotes with human-review explanation
    const silentSplit = detectSilentInternalOmission(
      "第一段歌词珍贵无比。第二段歌词应当向往。",
      "第一段歌词珍贵无比。到那一天，我相信有一些人会说：“第二段歌词应当向往。”",
    );
    expect(silentSplit?.part1).toBe("第一段歌词珍贵无比。");
    expect(silentSplit?.part2).toBe("第二段歌词应当向往。");
    expect(silentSplit?.omittedSource).toContain("到那一天");

    const hymnRepairResult: WorkflowRunResult = finalizeAndSelfCheckWorkflowResult(
      {
        workflowId: "script-to-article",
        title: "hymn-repair",
        langName: "越南语",
        modeLabel: "test",
        isRtl: false,
        stats: { totalRows: 1, matchedCount: 1, warningCount: 0, missingCount: 0, skippedCount: 0, commentCount: 0 },
        rows: [
          {
            rowIndex: 14,
            semantic: "hymn_lyrics",
            status: "matched",
            chinese: "2　前半段宝贵歌词内容。后半段追求与向往内容。",
            english: "2  First precious stanza clause. Second yearning and pursuit clause.",
            targetBefore: "",
            targetAfter:
              "2  Phần đầu lời ca quý giá. Khi ngày đó đến, Ta tin sẽ có một số người nói: “Phần sau lời ca khao khát và hướng đến.",
            note: "神话语诗歌",
          },
        ],
      },
      viRule,
    );
    expect(hymnRepairResult.rows[0].comment).toContain("左右双引号数量不闭合");

    const repaired = await repairFlaggedRowsWithAi(hymnRepairResult, viRule, {
      enabled: true,
      hasKeys: true,
      model: "gemini-3.8-flash",
      runner: async <T>() =>
        ({
          items: [
            {
              id: "r_14",
              correctedTarget: "2  Phần đầu lời ca quý giá. Phần sau lời ca khao khát và hướng đến.",
              explanationZh:
                "删去原单篇中英文已省去的过渡语「Khi ngày đó đến, Ta tin sẽ có một số người nói: “」以闭合引号并对应英文",
            },
          ],
        }) as unknown as T,
    });
    expect(repaired).toBe(1);
    expect(hymnRepairResult.rows[0].targetAfter).toBe(
      "2  Phần đầu lời ca quý giá. Phần sau lời ca khao khát và hướng đến.",
    );
    expect(hymnRepairResult.rows[0].status).toBe("warning");
    expect(hymnRepairResult.rows[0].note).toContain("AI 已对照英文自动纠正");
    expect(hymnRepairResult.rows[0].comment).toContain("Khi ngày đó đến");
    expect(hymnRepairResult.rows[0].comment).not.toContain("左右双引号数量不闭合");
    expect(hymnRepairResult.rows[0].targetRuns?.[0]?.bold).toBe(false);
    expect(hymnRepairResult.rows[0].targetRuns?.[1]?.bold).toBe(true);
  });

  it("handles French 摘自汇总 E/F/G/H/I headers, 法语(示例) config rows, and mid-quote (No.) cropping cleanly", () => {
    const cell = (text: string, url?: string) => ({ text, ...(url ? { url } : {}) });
    // 1. French 摘自汇总 layout where E="括号版摘自" (Chinese!) and I="法语括号版+书名的摘自"
    const frCatGrid: RichSheetGrid = [
      [
        cell(""),
        cell("中文"),
        cell("英语"),
        cell("法文目录"),
        cell("括号版摘自"),
        cell("单独一行的摘自"),
        cell("三语定稿"),
        cell("独一行+书名的摘自"),
        cell("法语括号版+书名的摘自"),
        cell("LRC摘自"),
      ],
      [
        cell(""),
        cell("你与神的关系如何"),
        cell("How Is Your Relationship With God?"),
        cell("Quelle est ta relation avec Dieu ?"),
        cell("《话・卷一　神的显现与作工・你与神的关系如何》"),
        cell("——《话・卷一　神的显现与作工・你与神的关系如何》"),
        cell("https://docs.google.com/document/d/fr_vol1_rel/edit", "https://docs.google.com/document/d/fr_vol1_rel/edit"),
        cell("– La Parole, vol. 1 : L’apparition et l’œuvre de Dieu, Quelle est ta relation avec Dieu ?"),
        cell("(La Parole, vol. 1 : L’apparition et l’œuvre de Dieu, Quelle est ta relation avec Dieu ?)."),
        cell("Extrait de La Parole, vol. 1 : L’apparition et l’œuvre de Dieu"),
      ],
      [
        cell(""),
        cell("尽好本分起码得具备良心理智"),
        cell("To Perform One’s Duty Well, One Must at Least Be Possessed of a Conscience and Reason"),
        cell("Pour bien accomplir son devoir, il faut au moins avoir une conscience et de la raison"),
        cell("《话・卷三　末世基督座谈纪要・尽好本分起码得具备良心理智》"),
        cell("——《话・卷三　末世基督座谈纪要・尽好本分起码得具备良心理智》"),
        cell("https://docs.google.com/document/d/fr_vol3_duty/edit", "https://docs.google.com/document/d/fr_vol3_duty/edit"),
        cell("– La Parole, vol. 3 : Les discours du Christ des derniers jours, Pour bien accomplir son devoir, il faut au moins avoir une conscience et de la raison"),
        cell("(La Parole, vol. 3 : Les discours du Christ des derniers jours, Pour bien accomplir son devoir, il faut au moins avoir une conscience et de la raison)."),
        cell("Extrait de La Parole, vol. 3"),
      ],
    ];

    const frEntries = parseArticleCatalogSheet(frCatGrid);
    expect(frEntries.length).toBe(2);
    expect(frEntries[1].targetCite).toContain("– La Parole, vol. 3");
    expect(frEntries[1].targetBracketCite).toBe(
      "(La Parole, vol. 3 : Les discours du Christ des derniers jours, Pour bien accomplir son devoir, il faut au moins avoir une conscience et de la raison).",
    );

    const frRule = resolvePunctuationRule("法语");
    const frCat: LanguageCatalog = {
      langName: "法语",
      rule: frRule,
      articles: frEntries,
      citations: [],
      hymns: [],
      bibleEntries: [],
      idioms: [],
      rosterEntries: [],
      commonFixedTerms: new Map(),
      godSaysText: "Dieu dit :",
      lordsPrayer: [],
      articleDocsCache: new Map(),
    };

    const inlineCite = formatArticleCitation(
      "（《话・卷三　末世基督座谈纪要・尽好本分起码得具备良心理智》）",
      "god_words",
      frCat,
      frRule,
      false,
    );
    expect(inlineCite).toBe(
      "(La Parole, vol. 3 : Les discours du Christ des derniers jours, Pour bien accomplir son devoir, il faut au moins avoir une conscience et de la raison)",
    );

    // 2. Excel template row where user kept "(示例)" as "法语(示例)"
    const parsedCfg = parseCloudConfigSheets(
      new Map([
        [
          "2_表内列位置定位",
          [
            [cell("语系"), cell("表格名称"), cell("表头行"), cell("列1"), cell("列2"), cell("列3"), cell("列4"), cell("列5"), cell("列6"), cell("列7"), cell("列8"), cell("列9"), cell("列10")],
            [cell("法语(示例)(说明)"), cell("摘自汇总"), cell("表头行"), cell("中文括号"), cell("中文单行"), cell("中文篇名"), cell("英文篇名"), cell("篇名"), cell("单篇链接"), cell("破折号版"), cell("括号版"), cell("from版"), cell("卷四破折号")],
            [cell("法语(示例)"), cell("摘自汇总"), cell("1"), cell("E"), cell("F"), cell("B"), cell("C"), cell("D"), cell("G"), cell("H"), cell("I"), cell(""), cell("M")],
          ],
        ],
      ]),
    );
    expect(parsedCfg.colsByLang["法语"]?.catalogZhBracketCol).toBe("E");
    expect(parsedCfg.colsByLang["法语"]?.catalogTargetBracketCiteCol).toBe("I");
    // Unconfigured tables (e.g. bible) remain undefined on colsByLang["法语"], while configured 摘自汇总 strictly reads specified columns without header guessing
    expect(parsedCfg.colsByLang["法语"]?.bibleTargetCol).toBeUndefined();
    const strictFrEntries = parseArticleCatalogSheet(frCatGrid, parsedCfg.colsByLang["法语"]);
    expect(strictFrEntries[0].targetCite).toContain("– La Parole, vol. 1");
    expect(strictFrEntries[0].targetBracketCite).toContain("(La Parole, vol. 1");
    expect(strictFrEntries[0].targetSubtitleBandCite).toBeUndefined();

    // 3. Mid-quote blue non-bold "（不是。）" / "(No.)" stays inside ONE single god_words_block
    const segs = extractStyledSegmentsFromRow({
      rowIndex: 4,
      rawXml: "",
      cells: [
        {
          text: "神说：“前半句责备的话，你们是不是这样的人？（不是。）后半句警戒的话。”（《话・卷三》）",
          hasBlue: true,
          hasGreen: false,
          hasBold: true,
          colors: ["0000FF"],
          maxSzHalfPt: 24,
          minSzHalfPt: 21,
          paragraphs: [
            {
              text: "",
              runs: [
                { text: "神说：“", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "前半句责备的话，你们是不是这样的人？", color: "0000FF", bold: true, szHalfPt: 24 },
                { text: "（不是。）", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "后半句警戒的话。", color: "0000FF", bold: true, szHalfPt: 24 },
                { text: "”", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "（《话・卷三》）", color: "0000FF", bold: false, szHalfPt: 21 },
              ],
            },
          ],
        },
        {
          text: 'God says: “First reproving clause. Are you the same way? (No.) Second warning clause” (The Word, Vol. 3).',
          hasBlue: true,
          hasGreen: false,
          hasBold: true,
          colors: ["0000FF"],
          maxSzHalfPt: 24,
          minSzHalfPt: 21,
          paragraphs: [
            {
              text: "",
              runs: [
                { text: "God says: “", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "First reproving clause. Are you the same way? ", color: "0000FF", bold: true, szHalfPt: 24 },
                { text: "(No.) ", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "Second warning clause", color: "0000FF", bold: true, szHalfPt: 24 },
                { text: "” ", color: "0000FF", bold: false, szHalfPt: 24 },
                { text: "(The Word, Vol. 3)", color: "0000FF", bold: false, szHalfPt: 21 },
              ],
            },
          ],
        },
      ],
    });
    const godBlocks = segs.filter((s) => s.kind === "god_words_block");
    expect(godBlocks.length).toBe(1);
    expect(godBlocks[0].bodyZh).toContain("（不是。）后半句警戒的话");
    expect(godBlocks[0].bodyEn).toContain("(No.) Second warning clause");

    // 4. snapSegmentToVerbatimSource tolerates French œ/coeur & question marks, and offline fallback slices unquoted leading sentences
    const fullFrPara =
      "Les gens volontaires première phrase. Deuxième phrase non citée. Si tu ne fais pas d'effort dans l'œuvre avec ton cœur : Êtes-vous ainsi ? (Non.) Si vous ne repentez pas, vous serez éliminés.";
    const snappedFr = snapSegmentToVerbatimSource(
      "Si tu ne fais pas d’effort dans l’oeuvre avec ton coeur: Etes-vous ainsi? (Non.) Si vous ne repentez pas, vous serez éliminés",
      fullFrPara,
    );
    expect(snappedFr).toBe(
      "Si tu ne fais pas d'effort dans l'œuvre avec ton cœur : Êtes-vous ainsi ? (Non.) Si vous ne repentez pas, vous serez éliminés.",
    );

    frCat.articleDocsCache.set("https://docs.google.com/document/d/fr_vol3_duty/edit", [
      {
        chinese: "第一句未引用的话。第二句未引用的话。如果你不真下功夫：你们是不是这样的人？（不是。）如果不悔改就得淘汰。",
        english:
          "First unquoted sentence. Second unquoted sentence. If you do not really make an effort: Are you the same way? (No.) If you do not repent, you must be eliminated.",
        target: fullFrPara,
      },
    ]);
    const offlineCropped = lookupGodWordsInCatalog(
      "神说：“如果你不真下功夫：你们是不是这样的人？（不是。）如果不悔改就得淘汰。”",
      "God says: “If you do not really make an effort: Are you the same way? (No.) If you do not repent, you must be eliminated.”",
      frCat,
      frRule,
    );
    expect(offlineCropped.found).toBe(true);
    expect(offlineCropped.targetText.startsWith("Si tu ne fais pas d’effort")).toBe(true);
    expect(offlineCropped.targetText).not.toContain("Les gens volontaires");

    // 5. Section header row (《话・卷三　末世基督座谈纪要・第三部分》, empty G link) + child 选段 rows underneath (G links populated, H/I empty)
    const part3Grid: RichSheetGrid = [
      frCatGrid[0],
      [
        cell(""),
        cell("第三部分"),
        cell("Part Three"),
        cell("Troisième partie"),
        cell("《话・卷三　末世基督座谈纪要・第三部分》"),
        cell("——《话・卷三　末世基督座谈纪要・第三部分》"),
        cell(""),
        cell("– La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie"),
        cell("(La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie)."),
        cell("Extrait de La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie"),
      ],
      [
        cell(""),
        cell("1-9 怎样对待真理"),
        cell("Words on How to Approach the Truth"),
        cell("Paroles sur la manière d’aborder la vérité"),
        cell("选段1-9"),
        cell("选段1-9"),
        cell("https://docs.google.com/document/d/fr_part3_1_9/edit", "https://docs.google.com/document/d/fr_part3_1_9/edit"),
        cell(""),
        cell(""),
        cell(""),
      ],
      [
        cell(""),
        cell("49-58 如何解决败坏性情"),
        cell("Words on How to Resolve Corrupt Dispositions"),
        cell("Paroles sur la manière de résoudre les tempéraments corrompus"),
        cell("选段49-58"),
        cell("选段49-58"),
        cell("https://docs.google.com/document/d/fr_part3_49_58/edit", "https://docs.google.com/document/d/fr_part3_49_58/edit"),
        cell(""),
        cell(""),
        cell(""),
      ],
    ];

    const part3Entries = parseArticleCatalogSheet(part3Grid, parsedCfg.colsByLang["法语"]);
    const parentPart3 = findArticleInCatalog(part3Entries, "《话・卷三　末世基督座谈纪要・第三部分》");
    expect(parentPart3).toBeDefined();
    expect(parentPart3?.docUrl).toBe("");
    expect(parentPart3?.childDocUrls).toEqual([
      "https://docs.google.com/document/d/fr_part3_1_9/edit",
      "https://docs.google.com/document/d/fr_part3_49_58/edit",
    ]);
    expect(parentPart3?.targetBracketCite).toBe(
      "(La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie).",
    );
  });

  it("compares semantic versions accurately in server/updater.mjs", async () => {
    const updater = await import("../server/updater.mjs");
    expect(updater.compareSemver("0.0.2", "0.0.1")).toBe(1);
    expect(updater.compareSemver("v0.0.10", "0.0.2")).toBe(1);
    expect(updater.compareSemver("0.0.2", "v0.0.2")).toBe(0);
    expect(updater.compareSemver("0.0.1", "0.1.0")).toBe(-1);
    const { APP_VERSION } = await import("../src/platform/version");
    expect(updater.getAppCurrentVersion()).toBe(APP_VERSION);
  });

  it("handles Ukrainian 3-level nested quotes « ‘ “ ” ’ » + ’ apostrophe, Italian rules, report fixed headings, and Korean 5 script-to-article rules", async () => {
    // 1. Ukrainian 3-level nested quotes + legacy cloud rule auto-upgrade
    const legacyRows = [
      ["语系", "识别别名", "左双引号", "右双引号", "内层左单引号", "内层右单引号", "三级引号左", "三级引号右", "撇号", "剧本省略号", "逗号在引号内", "句号位置", "句号+引号位置", "问号、感叹号+引号句号位置", "圣经摘自句点", "仅单排通用摘自", "句末句号(无填无)"],
      ["乌克兰语", "乌克兰语、乌语", "«", "»", '"', '"', "'", "'", "'", "…", "否", "引号外", "", "?».\n!».", "同英文", "否", "."],
      ["意大利语", "意大利语、意语", '"', '"', "'", "'", '"', '"', "'", "[…]", "否", "引号外", "", "", "同英文", "否", "."],
    ];
    const upgraded = parseCloudConfigSheets(
      new Map([[CONFIG_TEMPLATE_SHEET_NAMES.rules, legacyRows.map((r) => r.map((text) => ({ text })))]]),
    );
    const ukRule = resolvePunctuationRule("乌克兰语", upgraded.rules);
    expect(ukRule.singleOpen).toBe("‘");
    expect(ukRule.tertiaryOpen).toBe("“");
    expect(ukRule.apostrophe).toBe("’");
    expect(
      formatQuotedBlockLines(
        [`Виконуючи обов'язок, він подумав: "Хтось сказав: 'Це Боже ім'я' сьогодні".`],
        ukRule,
        true,
        false,
      )[0],
    ).toBe(`«Виконуючи обов’язок, він подумав: ‘Хтось сказав: “Це Боже ім’я” сьогодні’».`);

    // 2. Italian curly quotes/apostrophe + lowercase author 'di' + French d’“...”
    const itRule = resolvePunctuationRule("意大利语", upgraded.rules);
    expect(itRule.doubleOpen).toBe("“");
    expect(itRule.singleOpen).toBe("‘");
    expect(itRule.apostrophe).toBe("’");
    expect(itRule.periodMode).toBe("sentence_inside_phrase_outside");
    expect(applyLanguageSpecialCleanup("Di Liu Yan, Cina", "it", { isAuthor: true })).toBe("di Liu Yan, Cina");
    expect(applyLanguageSpecialCleanup(`L'uomo ha detto:"Non c'è dubbio".`, "it")).toBe(
      `L’uomo ha detto: “Non c’è dubbio”.`,
    );
    expect(applyLanguageSpecialCleanup(`« Il est digne d'"être appelé un être humain" »`, "fr")).toBe(
      `« Il est digne d’“être appelé un être humain” »`,
    );

    // Helper for synthetic RichDocxDocument
    const enc = new TextEncoder();
    const makeDoc = async (rowsSpec: Array<{ c0: Array<{ text: string; color?: string; bold?: boolean; szHalfPt?: number }>; c1: Array<{ text: string; color?: string; bold?: boolean; szHalfPt?: number }> }>) => {
      const xml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl>` +
        `<w:tblGrid><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/></w:tblGrid>` +
        rowsSpec.map(() => `<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc></w:tr>`).join("") +
        `</w:tbl></w:body></w:document>`;
      const empty = await parseRichDocx(
        await packZipEntries(
          new Map([
            ["word/document.xml", enc.encode(xml)],
            ["[Content_Types].xml", enc.encode(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`)],
            ["word/_rels/document.xml.rels", enc.encode(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`)],
          ]),
          true,
        ),
      );
      return parseRichDocx(
        await buildUpdatedDocx(
          empty,
          rowsSpec.map((r, rowIndex) => ({ rowIndex, col0: { runs: r.c0 }, col1: { runs: r.c1 }, col2: { runs: [{ text: "" }] } })),
          [],
        ),
      );
    };

    // 3. Report-to-article fixed section headings without language preset: leave blank with comment and NEVER jump cursor!
    const repDocx = await makeDoc([
      { c0: [{ text: "44. 莫桑比克见证", color: "0000FF", bold: true }], c1: [{ text: "44. Mozambique Testimony", color: "0000FF", bold: true }] },
      { c0: [{ text: "重点提要", color: "0000FF", bold: true }], c1: [{ text: "Highlights", color: "0000FF", bold: true }] },
      { c0: [{ text: "我们在逼迫中站住了见证。" }], c1: [{ text: "We stood firm in witness amid persecution." }] },
      { c0: [{ text: "主播结语", color: "0000FF", bold: true }], c1: [{ text: "Closing Remarks", color: "0000FF", bold: true }] },
      { c0: [{ text: "感谢收看本期节目。" }], c1: [{ text: "Thank you for watching today’s program." }] },
    ]);
    const repScript = gridToScriptDocument("Report", [
      ["Line", "Character", "Chinese", "English", "Tagalog", "Filter"],
      ["1", "标题", "莫桑比克见证", "Mozambique Testimony", "Patotoo sa Mozambique", ""],
      ["2", "字幕", "我们在逼迫中站住了见证。", "We stood firm in witness amid persecution.", "Nanindigan kami sa patotoo sa gitna ng pag-uusig.", ""],
      ["3", "主持人", "感谢收看本期节目。", "Thank you for watching today’s program.", "Salamat sa panonood ng programa ngayon.", ""],
    ]);
    const repRes = runReportToArticle({
      reportKind: "church_life",
      langName: "菲律宾语",
      rule: resolvePunctuationRule("菲律宾语"),
      hostGender: "female",
      zhEnDocx: repDocx,
      scriptDoc: repScript,
    });
    expect(repRes.stats.missingCount).toBe(0);
    expect(repRes.rows[1].targetAfter).toBe("");
    expect(repRes.rows[1].comment).toContain("重点提要");
    expect(repRes.rows[2].targetAfter).toBe("Nanindigan kami sa patotoo sa gitna ng pag-uusig.");
    expect(repRes.rows[3].targetAfter).toBe("");
    expect(repRes.rows[3].comment).toContain("主播结语");
    expect(repRes.rows[4].targetAfter).toContain("Salamat sa panonood");

    // 4. Trailing non-bold parenthetical congregation response `(Yes.)` / `（明白。）` kept inside bodyEn/bodyZh
    const congDoc = await makeDoc([
      {
        c0: [
          { text: "神说：“", color: "0000FF" },
          { text: "明白了吧？", color: "0000FF", bold: true },
          { text: "（明白。）”", color: "0000FF" },
        ],
        c1: [
          { text: "God says: “", color: "0000FF" },
          { text: "You understand this, right?", color: "0000FF", bold: true },
          { text: " (Yes.)”", color: "0000FF" },
        ],
      },
    ]);
    const congSeg = extractStyledSegmentsFromRow(congDoc.rows[0])[0];
    expect(congSeg.bodyZh).toBe("明白了吧？（明白。）");
    expect(congSeg.bodyEn).toBe("You understand this, right? (Yes.)");

    // 5. Korean 5 script-to-article fixes
    const koRule = resolvePunctuationRule("韩语");
    const koTemplate = await makeDoc([
      { c0: [{ text: "1. 按原则尽本分", color: "0000FF", bold: true }], c1: [{ text: "1. Doing Duty by Principles", color: "0000FF", bold: true }] },
      {
        c0: [
          { text: "看到神的话。" },
          { text: "全能神说：“", color: "0000FF" },
          { text: "如果你看见他身上有明显违背真理原则的问题，你也不指出、不揭露、不帮助，还认为跟他是最好的朋友，这是不是害了他？", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷三　末世基督座谈纪要・怎样解决败坏性情》", color: "0000FF", szHalfPt: 21 },
          { text: "读完神的话我才明白，“看透不说透，还是好朋友”这话是撒但的处世哲学。正如神说的，“" },
          { text: "我曾经以‘耶和华’这个名字在以色列作过工", color: "0000FF", bold: true },
          { text: "。”", color: "0000FF" },
        ],
        c1: [
          { text: "I read God’s words. " },
          { text: "Almighty God says: “", color: "0000FF" },
          { text: "If you see problems in them that clearly violate truth principles, yet you fail to point these out, expose them, or offer help, and still consider yourself their best friend, are you not harming them?", color: "0000FF", bold: true },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 3. The Discourses of Christ of the Last Days. How to Resolve Corrupt Dispositions)", color: "0000FF", szHalfPt: 21 },
          { text: ". Only after reading God’s words did I understand that “Seeing problems without speaking of them keeps good friends” is a satanic philosophy. Just as God said, “" },
          { text: "I was once known as Jehovah in Israel.", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
        ],
      },
      { c0: [{ text: "后来，我又看到神交通的带领工人的职责中说：" }], c1: [{ text: "Later, I also read what God fellowshipped in the responsibilities of leaders and workers:" }] },
      { c0: [{ text: "“一、带领工人必须带领神选民吃喝神的话；", color: "0000FF", bold: true }], c1: [{ text: "“1. Leaders and workers must lead God’s chosen people to eat and drink God’s words;", color: "0000FF", bold: true }] },
      { c0: [{ text: "二、带领工人必须掌握各部分工作原则。”", color: "0000FF", bold: true }], c1: [{ text: "2. Leaders and workers must grasp the principles of each part of the work.”", color: "0000FF", bold: true }] },
      { c0: [{ text: "——《话・卷五　带领工人的职责》", color: "0000FF", szHalfPt: 21 }], c1: [{ text: "—The Word, Vol. 5. The Responsibilities of Leaders and Workers", color: "0000FF", szHalfPt: 21 }] },
    ]);
    const koScript = gridToScriptDocument("KoreanScript", [
      ["Line", "Character", "Chinese", "English", "Korean", "Filter"],
      ["0", "标题", "按原则尽本分", "Doing Duty by Principles", "원칙에 따라 본분을 이행해요", ""],
      ["1", "旁白", "看到神的话。", "I read God’s words.", "하나님 말씀을 보았습니다.", ""],
      ["2", "神话", "全能神说：“如果你看见他身上有明显违背真理原则的问题，你也不指出、不揭露、不帮助，还认为跟他是最好的朋友，这是不是害了他？”", "Almighty God says: “If you see problems in them that clearly violate truth principles, yet you fail to point these out, expose them, or offer help, and still consider yourself their best friend, are you not harming them?”", "", "神话"],
      ["3", "摘自", "——《话・卷三　末世基督座谈纪要・怎样解决败坏性情》", "—The Word, Vol. 3. The Discourses of Christ of the Last Days. How to Resolve Corrupt Dispositions", "", "摘自"],
      ["4", "旁白", "读完神的话我才明白，“看透不说透，还是好朋友”这话是撒但的处世哲学。", "Only after reading God’s words did I understand that “Seeing problems without speaking of them keeps good friends” is a satanic philosophy.", "하나님 말씀을 읽고 나서야 깨달았어요. “문제가 보여도 말하지 않아야 좋은 친구다.”라는 말은 일종의 사탄의 처세 철학이에요.", ""],
      ["5", "旁白", "正如神说的，", "Just as God said,", "하나님께서 말씀하신 것처럼,", ""],
      ["6", "神话", "“我曾经以‘耶和华’这个名字在以色列作过工。”", "“I was once known as Jehovah in Israel.”", "", "神话"],
      ["7", "旁白", "后来，我又看到神交通的带领工人的职责中说：", "Later, I also read what God fellowshipped in the responsibilities of leaders and workers:", "나중에 또 리더와 일꾼의 직책에 대해 교통하신 하나님 말씀을 보게 됐어요.", ""],
      ["8", "神话", "“一、带领工人必须带领神选民吃喝神的话；", "“1. Leaders and workers must lead God’s chosen people to eat and drink God’s words;", "", "神话"],
      ["9", "神话", "二、带领工人必须掌握各部分工作原则。”", "2. Leaders and workers must grasp the principles of each part of the work.”", "", "神话"],
      ["10", "摘自", "——《话・卷五　带领工人的职责》", "—The Word, Vol. 5. The Responsibilities of Leaders and Workers", "", "摘自"],
    ]);
    const koCatalog: LanguageCatalog = {
      langName: "韩语",
      rule: koRule,
      godSaysText: "전능하신 하나님이 말씀하셨다.",
      commonFixedTerms: new Map(),
      citations: [],
      hymns: [],
      bibleEntries: [],
      idioms: [],
      lordsPrayer: [],
      rosterEntries: [],
      articles: [
        {
          zhTitle: "怎样解决败坏性情",
          enTitle: "How to Resolve Corrupt Dispositions",
          targetTitle: "패괴 성품을 해결하는 방법",
          docUrl: "doc://k1",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・怎样解决败坏性情》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・怎样解决败坏性情》",
          targetCite: "─ <말씀・3권　말세 그리스도의 좌담 기록・패괴 성품을 해결하는 방법> 중에서",
          targetBracketCite: "(<말씀・3권　말세 그리스도의 좌담 기록・패괴 성품을 해결하는 방법> 중에서)",
        },
        {
          zhTitle: "救主早已驾着“白云”重归",
          enTitle: "",
          targetTitle: "",
          docUrl: "doc://k2",
          zhSubtitleCite: "",
          zhBracketCite: "",
          targetCite: "",
          targetBracketCite: "",
        },
        {
          zhTitle: "带领工人的职责",
          enTitle: "The Responsibilities of Leaders and Workers",
          targetTitle: "리더 일꾼의 직책",
          docUrl: "doc://k3",
          zhSubtitleCite: "——《话・卷五　带领工人的职责》",
          zhBracketCite: "《话・卷五　带领工人的职责》",
          targetCite: "─ <말씀・5권　리더 일꾼의 직책> 중에서",
          targetBracketCite: "(<말씀・5권　리더 일꾼의 직책> 중에서)",
        },
      ],
      articleDocsCache: new Map([
        ["doc://k1", [{ chinese: "如果你看见他身上有明显违背真理原则的问题，你也不指出、不揭露、不帮助，还认为跟他是最好的朋友，这是不是害了他？", english: "If you see problems in them that clearly violate truth principles, yet you fail to point these out, expose them, or offer help, and still consider yourself their best friend, are you not harming them?", target: "만약 그에게 진리 원칙에 명백히 위배되는 문제가 있는 것을 보고도 지적하거나 폭로하거나 돕지 않고 여전히 그와 가장 좋은 친구라고 여긴다면, 이는 그를 해치는 것이 아니겠느냐?" }]],
        ["doc://k2", [{ chinese: "我曾经以“耶和华”这个名字在以色列作过工。", english: "I was once known as Jehovah in Israel.", target: "나는 일찍이 ‘여호와’라는 이름으로 이스라엘에서 사역한 적이 있다." }]],
        ["doc://k3", [
          { chinese: "一、带领工人必须带领神选民吃喝神的话；", english: "1. Leaders and workers must lead God’s chosen people to eat and drink God’s words;", target: "제1조 리더와 일꾼은 반드시 하나님 선민을 이끌어 하나님 말씀을 먹고 마시게 해야 한다." },
          { chinese: "二、带领工人必须掌握各部分工作原则。", english: "2. Leaders and workers must grasp the principles of each part of the work.", target: "제2조 리더와 일꾼은 반드시 각 부분의 사역 원칙을 파악해야 한다." },
        ]],
      ]),
    };
    const koRes = runScriptToArticle({
      langName: "韩语",
      rule: koRule,
      templateDocx: koTemplate,
      scriptDoc: koScript,
      catalog: koCatalog,
    });
    expect(koRes.rows[1].targetAfter).toContain("전능하신 하나님께서 말씀하셨습니다. 『만약 그에게");
    expect(koRes.rows[1].targetAfter).toContain("(<말씀・3권　말세 그리스도의 좌담 기록・패괴 성품을 해결하는 방법> 중에서) 하나님 말씀을 읽고 나서야 깨달았어요.");
    expect(koRes.rows[1].targetAfter).toContain("“나는 일찍이 ‘여호와’라는 이름으로 이스라엘에서 사역한 적이 있다.”");
    expect(koRes.rows[2].targetAfter).toBe("나중에 또 리더와 일꾼의 직책에 대해 교통하신 하나님 말씀을 보게 됐어요.");
    expect(koRes.rows[3].targetAfter).not.toContain("『");
    expect(koRes.rows[4].targetAfter).not.toContain("』");
    expect(koRes.rows[5].targetAfter).toBe("─ <말씀・5권　리더 일꾼의 직책> 중에서");
  });
});
