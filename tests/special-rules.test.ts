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
import { DEFAULT_LANG_SHEET_COLS } from "../src/types/schema-config";
import {
  applyLanguageSpecialCleanup,
  collectLanguageSpecialComments,
  getLanguageTypographySpec,
  parseSpecialPointsXlsx,
} from "../src/catalog/special-rules";
import { buildConfigTemplateXlsx, parseCloudConfigSheets } from "../src/catalog/config-template";
import {
  parseArticleCatalogSheet,
  parseBibleLibrarySheet,
  parseHymnCatalogIndexSheet,
  stripLeadingHymnNumber,
} from "../src/catalog/sheet-parsers";
import {
  precomputeAiExcerptsIntoCatalog,
  snapSegmentToVerbatimSource,
} from "../src/ai/excerpt-extractor";
import { findArticleInCatalog } from "../src/engine/text-matcher";
import { parseRichDocx } from "../src/docx/docx-model";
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

describe("★各语种特殊点, 34-language typography & master tables", () => {
  it("parses the real ★各语种特殊点.xlsx and extracts language-specific flags accurately", async () => {
    const xlsxPath = path.join(WORKSPACE_ROOT, "★各语种特殊点.xlsx");
    const bytes = new Uint8Array(fs.readFileSync(xlsxPath));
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

    const sampleDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(
          path.join(
            WORKSPACE_ROOT,
            "1剧转文",
            "中英X_台前九_95_追求婚姻美满就能得到幸福吗_20260424_20260312.docx",
          ),
        ),
      ),
    );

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

    const persDocxBytes = new Uint8Array(
      fs.readFileSync(
        path.join(WORKSPACE_ROOT, "3报道转文", "3迫害报道", "中英稿-中英X_30_基督徒夫妇惨遭中共残酷迫害_20261003.docx"),
      ),
    );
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
    // Include parseRichDocx usage above; keep import tidy
    const dummy = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(
          path.join(
            WORKSPACE_ROOT,
            "1剧转文",
            "中英X_台前九_95_追求婚姻美满就能得到幸福吗_20260424_20260312.docx",
          ),
        ),
      ),
    );
    expect(dummy.rows.length).toBeGreaterThan(0);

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
    const parsedViBible = parseBibleLibrarySheet(viBibleGrid, DEFAULT_LANG_SHEET_COLS);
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
    const parsedVol6 = parseArticleCatalogSheet(viVol6Grid, DEFAULT_LANG_SHEET_COLS);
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
      "Đoạn đầu đây là sai lầm. … Đối với hôn nhân mà nói, đây là điều ngươi nên hiểu.",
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
  });
});
