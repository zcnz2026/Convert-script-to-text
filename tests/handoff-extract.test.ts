import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { LanguageCatalog } from "../src/catalog/catalog-types";
import { buildConfigTemplateXlsx, parseCloudConfigSheets } from "../src/catalog/config-template";
import {
  BUILTIN_SPECIAL_PROXY_TEMPLATES,
  formatHandoffOutputName,
  resolveDefaultHandoffPrefix,
  resolveHandoffSpecialProxyNote,
} from "../src/catalog/handoff-presets";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { readXlsxAllSheets } from "../src/docx/script-table-reader";
import { unzipEntries } from "../src/docx/zip-codec";
import { parseGoogleDriveFolderId } from "../src/google/drive-handoff-client";
import {
  buildMergedHandoffWorkbookBytes,
  generateHandoffWorkbookForLanguage,
  scanSourceScriptForHandoff,
} from "../src/workflows/handoff-extract";
import {
  type RichHandoffSourceScript,
  buildBuiltinFallbackHandoffTemplateXlsx,
  packMultipleFilesIntoZip,
  parseRichHandoffScriptXlsx,
} from "../src/xlsx/handoff-xlsx";

function makeMockCatalog(langName: string): LanguageCatalog {
  const rule = resolvePunctuationRule(langName);
  const isUk = rule.langCode === "uk";
  return {
    langName: rule.langName,
    rule,
    godSaysText: isUk ? "Бог каже:" : "Dieu dit :",
    commonFixedTerms: new Map(),
    citations: [],
    articles: [
      {
        zhTitle: "尽好本分起码得具备良心理智",
        enTitle: "To Perform One’s Duty Well, One Must at Least Be Possessed of a Conscience and Reason",
        targetTitle: isUk
          ? "Щоб добре виконувати свій обов’язок, треба принаймні мати совість і розум"
          : "Pour bien accomplir son devoir, il faut au moins être doté de conscience et de raison",
        docUrl: "https://docs.google.com/document/d/mock_doc_1/edit",
        zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・尽好本分起码得具备良心理智》",
        zhBracketCite: "《话・卷三　末世基督座谈纪要・尽好本分起码得具备良心理智》",
        targetCite: "",
      },
    ],
    articleDocsCache: new Map([
      [
        "https://docs.google.com/document/d/mock_doc_1/edit",
        [
          {
            chinese: "真心信神的人都是甘心情愿尽本分，不计较个人得失。不管你是不是追求真理的人，尽本分总得凭良心理智。",
            english:
              "People who truly believe in God perform their duties willingly, without calculating their own gains and losses. No matter whether you are someone who pursues the truth, you must rely on your conscience and reason.",
            target: isUk
              ? "Люди, які по-справжньому вірять у Бога, виконують свої обов’язки охоче, не підраховуючи власних здобутків і втрат. Незалежно від того, чи ти людина, яка прагне істини, ти мусиш покладатися на свою совість і розум."
              : "Les gens qui croient vraiment en Dieu accomplissent leurs devoirs volontairement, sans calculer leurs propres gains et pertes. Que tu sois ou non quelqu’un qui poursuit la vérité, tu dois compter sur ta conscience et ta raison.",
          },
        ],
      ],
    ]),
    bibleEntries: [
      {
        chapterRef: "马太福音 24:36",
        chinese: "那日子，那时辰，没有人知道，连天上的使者也不知道，子也不知道，惟独父知道。",
        english:
          "But of that day and hour knows no man, no, not the angels of heaven, but My Father only.",
        targetText: isUk
          ? "Про день же той і годину ніхто не знає: ні ангели небесні, ні Син, — лише Отець один."
          : "Pour ce qui est du jour et de l’heure, personne ne le sait, ni les anges des cieux, ni le Fils, mais le Père seul.",
      },
    ],
    idioms: [
      {
        zhVariants: ["人不为己，天诛地灭"],
        enVariants: ["Every man for himself and the devil take the hindmost"],
        targetText: isUk
          ? "Кожен сам за себе, а невдах під три чорти"
          : "Chacun pour soi et Dieu pour tous",
      },
      {
        zhVariants: ["枪打出头鸟"],
        enVariants: ["The bird that sticks its head out gets shot"],
        targetText: isUk
          ? "Високе дерево вітер ламає"
          : "Le clou qui dépasse appelle le marteau",
      },
      {
        zhVariants: ["事不关己，高高挂起"],
        enVariants: ["Let things drift if they do not affect one personally"],
        targetText: isUk
          ? "Моя хата скраю — нічого не знаю"
          : "Laissez les choses passer si elles ne vous affectent pas personnellement",
      },
      {
        zhVariants: ["多一事不如少一事"],
        enVariants: ["The less trouble, the better"],
        targetText: isUk
          ? "Менше клопоту — спокійніше жити"
          : "Moins il y a de problèmes, mieux c’est",
      },
      {
        zhVariants: ["明哲保身，但求无过"],
        enVariants: ["Sensible people are good at self-protection, seeking only to avoid making mistakes"],
        targetText: isUk
          ? "Мудра людина дбає про власну безпеку і прагне лише уникнути помилок"
          : "Les gens sensés savent se protéger, ils cherchent seulement à éviter de commettre des erreurs",
      },
    ],
    hymns: [],
    lordsPrayer: [],
    rosterEntries: [],
  };
}

describe("Tab 5: 送翻摘内容 (handoff-extract) core workflow & XLSX merging", () => {
  it("parses all 30 populated special proxy subtitle presets and formats output filenames accurately", () => {
    expect(Object.keys(BUILTIN_SPECIAL_PROXY_TEMPLATES).length).toBe(30);
    expect(resolveDefaultHandoffPrefix("乌克兰语")).toBe("EN-UA");
    expect(resolveDefaultHandoffPrefix("越南语")).toBe("EN-VN");

    const origProxyH =
      "Please use the provided template and change the people and country name according to the English\n\nPlease break this sentence into two lines after translating it by using \"//\"\nXX 目标语言的模版";
    const ukProxy = resolveHandoffSpecialProxyNote("乌克兰语", origProxyH);
    expect(ukProxy.foundPreset).toBe(true);
    expect(ukProxy.text).toContain("Свідчення Шари з Філіппін //переповіла Юлія");
    expect(ukProxy.text).not.toContain("XX 目标语言的模版");

    const frProxy = resolveHandoffSpecialProxyNote("法语", origProxyH);
    expect(frProxy.foundPreset).toBe(true);
    expect(frProxy.text).toContain("Ce témoignage de Florence, d'Indonésie, est raconté par Xiao Ning");
    // French has fullInstruction=true, so it must NOT duplicate the English instruction header twice
    expect((frProxy.text.match(/Please /g) || []).length).toBeLessThanOrEqual(2);

    const cloudName = formatHandoffOutputName(
      "EN-UA",
      "Why Was I Always Competing with Others?",
      "我为什么总跟人攀比",
      "20261217",
      "Need to translate: 12mins",
      false,
    );
    expect(cloudName).toBe("EN-UA Why Was I Always Competing with Others?-20261217 (12 mins)");

    const localName = formatHandoffOutputName(
      "EN-UA",
      "Why Was I Always Competing with Others?",
      "我为什么总跟人攀比",
      "20261217",
      "Need to translate: 12.5mins",
      true,
    );
    expect(localName).toBe("EN-UA Why Was I Always Competing with Others？-20261217 (12.5 mins)");

    expect(
      parseGoogleDriveFolderId("https://drive.google.com/drive/u/0/folders/1AbCdEfGhIjKlMnOpQrStUvWxYz123456"),
    ).toBe("1AbCdEfGhIjKlMnOpQrStUvWxYz123456");
  });

  it("extracts full idioms, multi-quote runs, half-clauses, half-sentences of God's words, skips No need to translate, and preserves English H prompts across N×M matrix", async () => {
    const syntheticScript: RichHandoffSourceScript = {
      id: "syn_1",
      sourceName: "测试送翻剧本.xlsx",
      sheetName: "Script",
      h1Text: "Need to translate: 12mins",
      e3ChineseTitle: "《我为什么总跟人攀比》",
      f3EnglishTitle: "Why Was I Always Competing with Others?",
      rows: [
        // Row 1 (index 0)
        [
          { text: "" },
          { text: "" },
          { text: "" },
          { text: "" },
          { text: "" },
          { text: "" },
          { text: "Glossary" },
          { text: "Need to translate: 12mins" },
        ],
        // Row 2 (index 1)
        [
          { text: "Line" },
          { text: "Start" },
          { text: "End" },
          { text: "Character" },
          { text: "Chinese" },
          { text: "English" },
          { text: "Target language" },
          { text: "Note" },
          { text: "字数" },
          { text: "筛选列" },
        ],
        // Row 3 (index 2): Title
        [
          { text: "1.0" },
          { text: "00:01" },
          { text: "00:04" },
          { text: "标题" },
          { text: "《我为什么总跟人攀比》", fillColorHex: "00FF00" },
          { text: "Why Was I Always Competing with Others?", fillColorHex: "00FF00" },
          { text: "", fillColorHex: "00FF00" },
          { text: "", fillColorHex: "00FF00" },
          { text: "11" },
          { text: "标题" },
        ],
        // Row 4 (index 3): Proxy subtitle row (Row 4/5)
        [
          { text: "2.0" },
          { text: "00:05" },
          { text: "00:09" },
          { text: "字幕" },
          { text: "本见证由海外基督徒代讲" },
          { text: "This testimony of Lin from China // is recounted by Sarah" },
          { text: "" },
          {
            text: 'Please use the provided template and change the people and country name according to the English\n\nPlease break this sentence into two lines after translating it by using "//"\nXX 目标语言的模版',
          },
          { text: "11" },
          { text: "代讲字幕" },
        ],
        // Row 5 (index 4): Full God's words block with G = "No need to translate" -> MUST BE SKIPPED!
        [
          { text: "10.0" },
          { text: "01:00" },
          { text: "01:20" },
          { text: "神的话" },
          {
            text: "真心信神的人都是甘心情愿尽本分，不计较个人得失。",
            fontColorHex: "0000FF",
          },
          {
            text: "People who truly believe in God perform their duties willingly, without calculating their own gains and losses.",
            fontColorHex: "0000FF",
          },
          { text: "No need to translate" },
          { text: "" },
          { text: "24" },
          { text: "神话" },
        ],
        // Row 6 (index 5): Two back-to-back blue Satanic poisons in ONE blue run
        [
          { text: "15.0" },
          { text: "02:00" },
          { text: "02:10" },
          { text: "主角" },
          {
            text: "我凭着“事不关己，高高挂起”“多一事不如少一事”活着。",
            runs: [
              { text: "我凭着", colorHex: "000000" },
              { text: "“事不关己，高高挂起”“多一事不如少一事”", colorHex: "0000FF" },
              { text: "活着。", colorHex: "000000" },
            ],
          },
          {
            text: 'I lived by "Let things drift if they do not affect one personally" and "The less trouble, the better."',
            runs: [
              { text: "I lived by ", colorHex: "000000" },
              {
                text: '"Let things drift if they do not affect one personally"',
                colorHex: "0000FF",
              },
              { text: " and ", colorHex: "000000" },
              { text: '"The less trouble, the better."', colorHex: "0000FF" },
            ],
          },
          { text: "" },
          { text: "Only translate the parts in black text." },
          { text: "27" },
          { text: "含撒但毒素" },
        ],
        // Row 7 (index 6): Half-clause idiom alignment ("人不为己" without "天诛地灭")
        [
          { text: "16.0" },
          { text: "02:11" },
          { text: "02:16" },
          { text: "主角" },
          {
            text: "我总觉得“人不为己”就是天经地义的。",
            runs: [
              { text: "我总觉得", colorHex: "000000" },
              { text: "“人不为己”", colorHex: "0000FF" },
              { text: "就是天经地义的。", colorHex: "000000" },
            ],
          },
          {
            text: 'I always thought "Every man for himself" was only natural.',
            runs: [
              { text: "I always thought ", colorHex: "000000" },
              { text: '"Every man for himself"', colorHex: "0000FF" },
              { text: " was only natural.", colorHex: "000000" },
            ],
          },
          { text: "" },
          { text: "Only translate the parts in black text." },
          { text: "18" },
          { text: "含撒但毒素" },
        ],
        // Row 8 (index 7): Single-sentence excerpt from a 2-sentence God's words paragraph (neither 1 sentence more nor less)
        [
          { text: "17.0" },
          { text: "02:17" },
          { text: "02:26" },
          { text: "主角" },
          {
            text: "正如神的话说：“真心信神的人都是甘心情愿尽本分，不计较个人得失。”",
            runs: [
              { text: "正如神的话说：", colorHex: "000000" },
              { text: "“真心信神的人都是甘心情愿尽本分，不计较个人得失。”", colorHex: "0000FF" },
            ],
          },
          {
            text: 'Just as God’s words say, "People who truly believe in God perform their duties willingly, without calculating their own gains and losses."',
            runs: [
              { text: "Just as God’s words say, ", colorHex: "000000" },
              {
                text: '"People who truly believe in God perform their duties willingly, without calculating their own gains and losses."',
                colorHex: "0000FF",
              },
            ],
          },
          { text: "" },
          { text: "Only translate the parts in black text." },
          { text: "32" },
          { text: "含神话" },
        ],
      ],
    };

    const scanned = scanSourceScriptForHandoff(syntheticScript);
    // Row 5 (No need to translate) MUST NOT be in tasks! Only Row 4 (proxy), Row 6, Row 7, Row 8 = 4 tasks
    expect(scanned.tasks.map((t) => t.lineNumber)).toEqual(["2.0", "15.0", "16.0", "17.0"]);

    const ukTpl = await buildBuiltinFallbackHandoffTemplateXlsx("乌克兰语");
    const frTpl = await buildBuiltinFallbackHandoffTemplateXlsx("法语");

    const wbUk = await generateHandoffWorkbookForLanguage({
      scanned,
      target: {
        langName: "乌克兰语",
        templateXlsxBytes: ukTpl,
        catalog: makeMockCatalog("乌克兰语"),
      },
      dateYmd: "20261219",
    });
    const wbFr = await generateHandoffWorkbookForLanguage({
      scanned,
      target: {
        langName: "法语",
        templateXlsxBytes: frTpl,
        catalog: makeMockCatalog("法语"),
      },
      dateYmd: "20261219",
    });

    expect(wbUk.stats.matchedCount).toBe(4);
    expect(wbFr.stats.matchedCount).toBe(4);

    // Check Row 6 (two back-to-back idioms): preserves English prompt + 2 target lines
    const ukRow6 = wbUk.evaluatedRows.find((r) => r.lineNumber === "15.0")!;
    expect(ukRow6.noteAfter).toBe(
      "Only translate the parts in black text.\nМоя хата скраю — нічого не знаю\nМенше клопоту — спокійніше жити",
    );

    // Check Row 7 (half-clause idiom "人不为己" -> first clause only, NOT "а невдах під три чорти"!)
    const ukRow7 = wbUk.evaluatedRows.find((r) => r.lineNumber === "16.0")!;
    expect(ukRow7.noteAfter).toContain("Only translate the parts in black text.\n");
    expect(ukRow7.noteAfter).toContain("Кожен сам за себе");
    expect(ukRow7.noteAfter).not.toContain("невдах під три чорти");

    // Check Row 8 (only 1st sentence of God's words quoted -> 2nd sentence MUST NOT be included!)
    const frRow8 = wbFr.evaluatedRows.find((r) => r.lineNumber === "17.0")!;
    expect(frRow8.noteAfter).toContain(
      "Les gens qui croient vraiment en Dieu accomplissent leurs devoirs volontairement, sans calculer leurs propres gains et pertes.",
    );
    expect(frRow8.noteAfter).not.toContain("Que tu sois ou non");

    // Merge into .xlsx and verify template preservation + ZIP packaging
    const ukBytes = await buildMergedHandoffWorkbookBytes(wbUk);
    const frBytes = await buildMergedHandoffWorkbookBytes(wbFr);
    const sheets = await readXlsxAllSheets(ukBytes);
    const scriptSheet = sheets.find((s) => s.name === "Script")!;
    expect(scriptSheet.rows[0][7]).toBe("Need to translate: 12mins");
    expect(scriptSheet.rows[1].length).toBeGreaterThanOrEqual(18); // Columns A..R preserved!
    expect(scriptSheet.rows[4][6]).toBe("No need to translate");
    expect(scriptSheet.rows[4][7]).toBe(""); // Untouched!
    expect(scriptSheet.rows[5][7]).toContain("Only translate the parts in black text.");
    expect(scriptSheet.rows[5][7]).toContain("Моя хата скраю");

    const zipBytes = await packMultipleFilesIntoZip([
      { fileName: wbUk.localFileName, bytes: ukBytes },
      { fileName: wbFr.localFileName, bytes: frBytes },
    ]);
    const unpacked = await unzipEntries(zipBytes);
    expect([...unpacked.keys()]).toEqual([wbUk.localFileName, wbFr.localFileName]);
  });

  it("round-trips Columns 11 & 12 (handoffLangPrefix & handoffTemplateUrl) in 1_资料表链接 config template", async () => {
    const xlsxBytes = buildConfigTemplateXlsx({
      linksByLang: {
        乌克兰语: {
          langName: "乌克兰语",
          articleCatalogUrl: "https://docs.google.com/spreadsheets/d/cat_uk/edit#gid=0",
          bibleSheetUrl: "",
          hymnSheetUrl: "",
          idiomSheetUrl: "",
          punctuationDocUrl: "",
          commonTermsUrl: "",
          godSaysUrl: "",
          lordsPrayerUrl: "",
          rosterSheetUrl: "",
          handoffLangPrefix: "EN-UA",
          handoffTemplateUrl: "https://docs.google.com/spreadsheets/d/tpl_uk_123/edit#gid=0",
        },
      },
      colsByLang: {},
      rules: [],
    });
    const tabs = await readXlsxAllSheets(xlsxBytes);
    const richMap = new Map(
      tabs.map((t) => [t.name, t.rows.map((r) => r.map((c) => ({ text: c })))]),
    );
    const parsed = parseCloudConfigSheets(richMap);
    expect(parsed.linksByLang["乌克兰语"]?.handoffLangPrefix).toBe("EN-UA");
    expect(parsed.linksByLang["乌克兰语"]?.handoffTemplateUrl).toBe(
      "https://docs.google.com/spreadsheets/d/tpl_uk_123/edit#gid=0",
    );
  });
});

const REAL_REF_DIR = "C:\\Users\\newnew\\Desktop\\开发\\断行\\资料";
const HAS_REAL_REF =
  fs.existsSync(path.join(REAL_REF_DIR, "EN-UA 送翻模版-20261117 ( mins)（副本）.xlsx")) &&
  fs.existsSync(path.join(REAL_REF_DIR, "《我为什么总跟人攀比》（副本）.xlsx")) &&
  fs.existsSync(path.join(REAL_REF_DIR, "《我为何不敢坚持原则》（副本）.xlsx"));

describe.runIf(HAS_REAL_REF)("Real Reference Spreadsheets Verification (EN-UA template + 2 source scripts)", () => {
  it("merges 《我为什么总跟人攀比》 & 《我为何不敢坚持原则》 into real EN-UA 送翻模版 preserving Glossary hyperlink, L-column validation, H1 duration, proxy template, and inline blue idioms", async () => {
    const tplBytes = new Uint8Array(
      fs.readFileSync(path.join(REAL_REF_DIR, "EN-UA 送翻模版-20261117 ( mins)（副本）.xlsx")),
    );
    const src1Bytes = new Uint8Array(
      fs.readFileSync(path.join(REAL_REF_DIR, "《我为什么总跟人攀比》（副本）.xlsx")),
    );
    const src2Bytes = new Uint8Array(
      fs.readFileSync(path.join(REAL_REF_DIR, "《我为何不敢坚持原则》（副本）.xlsx")),
    );

    const parsed1 = await parseRichHandoffScriptXlsx(src1Bytes, "《我为什么总跟人攀比》（副本）.xlsx");
    const parsed2 = await parseRichHandoffScriptXlsx(src2Bytes, "《我为何不敢坚持原则》（副本）.xlsx");

    expect(parsed1.sheetName).toBe("Script");
    expect(parsed1.h1Text).toBe("Need to translate: 12mins");
    expect(parsed1.f3EnglishTitle).toBe("Why Was I Always Competing with Others?");

    expect(parsed2.sheetName).toBe("Script");
    expect(parsed2.h1Text).toBe("Need to translate: 12.5mins");
    expect(parsed2.f3EnglishTitle).toBe("Why I Didn't Dare to Stick to Principles");

    const scan1 = scanSourceScriptForHandoff(parsed1);
    const scan2 = scanSourceScriptForHandoff(parsed2);

    // Script 1 has Row 5 special proxy subtitle ("代讲字幕" with "XX 目标语言的模版") and skips all "No need to translate" blocks
    expect(scan1.tasks.some((t) => t.kind === "proxy_template" && t.excelRowNumber === 5)).toBe(true);
    expect(
      scan1.tasks.every(
        (t) => !/no\s+need\s+to\s+translate/i.test(parsed1.rows[t.rowIndex]?.[6]?.text ?? ""),
      ),
    ).toBe(true);

    // Script 2 Row 5 has G5 = "No need to translate" (skipped!), while Line 53 (枪打出头鸟), Line 89 (2 Satanic poisons), Line 90 (明哲保身，但求无过) are extracted!
    expect(scan2.tasks.some((t) => t.excelRowNumber === 5)).toBe(false);
    const line53 = scan2.tasks.find((t) => t.lineNumber.replace(/\.0$/, "") === "53");
    const line89 = scan2.tasks.find((t) => t.lineNumber.replace(/\.0$/, "") === "89");
    const line90 = scan2.tasks.find((t) => t.lineNumber.replace(/\.0$/, "") === "90");
    expect(line53).toBeDefined();
    expect(line89?.blueItems.length).toBe(2);
    expect(line90).toBeDefined();

    const ukCat = makeMockCatalog("乌克兰语");
    const wb1 = await generateHandoffWorkbookForLanguage({
      scanned: scan1,
      target: { langName: "乌克兰语", templateXlsxBytes: tplBytes, catalog: ukCat },
      dateYmd: "20261219",
    });
    const wb2 = await generateHandoffWorkbookForLanguage({
      scanned: scan2,
      target: { langName: "乌克兰语", templateXlsxBytes: tplBytes, catalog: ukCat },
      dateYmd: "20261219",
    });

    expect(wb1.cloudTitle).toBe("EN-UA Why Was I Always Competing with Others?-20261219 (12 mins)");
    expect(wb2.cloudTitle).toBe("EN-UA Why I Didn't Dare to Stick to Principles-20261219 (12.5 mins)");

    // Check wb1 Row 5 proxy note
    expect(wb1.updatedNotesByRowIndex.get(4)).toContain("Свідчення Шари з Філіппін //переповіла Юлія");

    // Check wb2 Line 53, 89, 90 notes preserve English instruction + append Ukrainian idioms
    expect(wb2.updatedNotesByRowIndex.get(line53!.rowIndex)).toBe(
      "Only translate the parts in black text.\nВисоке дерево вітер ламає",
    );
    expect(wb2.updatedNotesByRowIndex.get(line89!.rowIndex)).toBe(
      "Only translate the parts in black text.\nМоя хата скраю — нічого не знаю\nМенше клопоту — спокійніше жити",
    );
    expect(wb2.updatedNotesByRowIndex.get(line90!.rowIndex)).toBe(
      "Only translate the parts in black text.\nМудра людина дбає про власну безпеку і прагне лише уникнути помилок",
    );

    // Verify merged XLSX XML integrity against real EN-UA template
    const merged2Bytes = await buildMergedHandoffWorkbookBytes(wb2);
    const mergedZip = await unzipEntries(merged2Bytes);
    const sheetXml = new TextDecoder().decode(mergedZip.get("xl/worksheets/sheet1.xml")!);
    // Preserves Glossary hyperlink (<hyperlinks>) & Mistake type dropdown (<dataValidations>) & updated H1
    expect(sheetXml).toContain("<hyperlinks>");
    expect(sheetXml).toContain("<dataValidations");
    expect(sheetXml).toContain("Need to translate: 12.5mins");
    expect(sheetXml).toContain("Моя хата скраю");
  });
});
