import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { LanguageCatalog } from "../src/catalog/catalog-types";
import { sanitizeSentencePeriodChar } from "../src/catalog/config-template";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { parseRichDocx } from "../src/docx/docx-model";
import { parseSafeOoxml, findAllDescendants, childElements } from "../src/docx/ooxml-tree";
import { gridToScriptDocument, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { packZipEntries, unzipEntries } from "../src/docx/zip-codec";
import {
  applyLanguagePunctuationRegexCleanups,
  inspectTextWithLanguagePunctRegex,
  parseCustomRegexRulesFromManualLines,
} from "../src/engine/punct-regex-checker";
import { formatQuotedBlockLines } from "../src/engine/punctuation";
import { findArticleInCatalog } from "../src/engine/text-matcher";
import { runExtractScriptureDoc } from "../src/workflows/extract-scripture";
import { syncTableCol3BlueRedBold } from "../src/workflows/part-merge";
import { runReportToArticle } from "../src/workflows/report-to-article";
import { runScriptToArticle } from "../src/workflows/script-to-article";
import {
  cropTrilingualParagraphToQuoteBoundaries,
  exportGodWordsTrilingualDocx,
  exportWorkflowResultToDocx,
  localizeBibleCitationFallback,
  resolveStandalone12DotEllipsis,
} from "../src/workflows/shared-helpers";
import { runTrilingualUpdate } from "../src/workflows/trilingual-update";

const ROUND2_ATT_DIR = path.resolve(
  __dirname,
  "..",
  "问题",
  "2026年12月23日",
  "剧本转文工作台问题 2026年12月23日_附件",
);
const HAS_ROUND2_SAMPLES = fs.existsSync(ROUND2_ATT_DIR);

async function makeStyledDocx(
  rows: Array<{
    cols: [string, string, string?];
    blueCols?: number[];
    boldCols?: number[];
    firstLineIndentTwips?: number;
    colRuns?: Array<Array<{ text: string; blue?: boolean; bold?: boolean; sz?: number }> | undefined>;
  }>,
): Promise<Uint8Array> {
  const escXml = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const colCount = rows.some((r) => r.cols[2] !== undefined) ? 3 : 2;
  const trs = rows
    .map((row) => {
      const pPr =
        row.firstLineIndentTwips !== undefined
          ? `<w:pPr><w:ind w:firstLine="${row.firstLineIndentTwips}"/></w:pPr>`
          : "";
      const tcs = Array.from({ length: colCount }, (_, ci) => {
        const customRuns = row.colRuns?.[ci];
        if (customRuns && customRuns.length > 0) {
          const runsXml = customRuns
            .map((cr) => {
              const rPr = `<w:rPr>${cr.bold ? "<w:b/>" : ""}${cr.blue ? '<w:color w:val="0000FF"/>' : ""}<w:sz w:val="${cr.sz ?? 24}"/></w:rPr>`;
              return `<w:r>${rPr}<w:t xml:space="preserve">${escXml(cr.text)}</w:t></w:r>`;
            })
            .join("");
          return `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p>${pPr}${runsXml}</w:p></w:tc>`;
        }
        const txt = row.cols[ci] ?? "";
        const isBlue = row.blueCols?.includes(ci) ?? false;
        const isBold = row.boldCols?.includes(ci) ?? false;
        const rPr = `<w:rPr>${isBold ? "<w:b/>" : ""}${isBlue ? '<w:color w:val="0000FF"/>' : ""}<w:sz w:val="24"/></w:rPr>`;
        return `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escXml(txt)}</w:t></w:r></w:p></w:tc>`;
      }).join("");
      return `<w:tr>${tcs}</w:tr>`;
    })
    .join("");

  const docXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/wordprocessingml/2006/main"`.replace(
      "wordprocessingml/wordprocessingml",
      "wordprocessingml",
    ) +
    `>` +
    `<w:body><w:tbl><w:tblGrid>${Array.from({ length: colCount }, () => `<w:gridCol w:w="4500"/>`).join("")}</w:tblGrid>${trs}</w:tbl></w:body>` +
    `</w:document>`;
  const ctXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `</Types>`;
  const rootRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;
  const docRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;

  const enc = new TextEncoder();
  return packZipEntries(
    new Map<string, Uint8Array>([
      ["[Content_Types].xml", enc.encode(ctXml)],
      ["_rels/.rels", enc.encode(rootRels)],
      ["word/_rels/document.xml.rels", enc.encode(docRels)],
      ["word/document.xml", enc.encode(docXml)],
    ]),
  );
}

function makeEmptyCatalog(langName: string): LanguageCatalog {
  return {
    langName,
    rule: resolvePunctuationRule(langName),
    articles: [],
    citations: [],
    specialCitations: [],
    bibleEntries: [],
    hymns: [],
    idioms: [],
    commonFixedTerms: new Map(),
    godSaysText: "",
    lordsPrayer: [],
    rosterEntries: [],
    articleDocsCache: new Map(),
  };
}

describe("2026-12-23 Round 2 Requirements & Multi-Language Bug Fixes", () => {
  it("exports companion _神话段落.docx for script-to-article & trilingual-update only (never for report-to-article)", async () => {
    const frRule = resolvePunctuationRule("法语");
    const frCat = makeEmptyCatalog("法语");
    const docUrl = "https://docs.google.com/document/d/fr_doc_1/edit";
    frCat.articles.push({
      zhBracketCite: "（《话・卷三　末世基督座谈纪要・第三部分》）",
      zhSubtitleCite: "《话・卷三　末世基督座谈纪要・第三部分》",
      zhTitle: "第三部分",
      enTitle: "Part Three",
      targetTitle: "Troisième partie",
      docUrl,
      targetCite: "— La Parole, vol. 3 : Les discours du Christ des derniers jours, « Troisième partie »",
      targetBracketCite: "(La Parole, vol. 3 : Les discours du Christ des derniers jours, « Troisième partie »)",
      targetSubtitleBandCite: "",
    });
    frCat.articleDocsCache.set(docUrl, [
      {
        chinese: "前一句背景神话。神对每一个人都是公平的，只要人真心寻求真理，神就会开启带领人。后一句总结神话。",
        english:
          "Preceding context sentence. God is fair to everyone; as long as people genuinely seek the truth, God will enlighten and guide them. Concluding context sentence.",
        target:
          "Phrase précédente. Dieu est juste envers chacun ; tant que l’homme cherche sincèrement la vérité, Dieu l’éclairera et le guidera. Phrase suivante.",
      },
    ]);

    const tplBytes = await makeStyledDocx([
      { cols: ["经历见证标题", "Testimony Title"], blueCols: [0, 1], boldCols: [0, 1] },
      { cols: ["我读了一段神的话：", "I read a passage of God’s words:"] },
      {
        cols: [
          "“神对每一个人都是公平的，只要人真心寻求真理，神就会开启带领人。”",
          "“God is fair to everyone; as long as people genuinely seek the truth, God will enlighten and guide them.”",
        ],
        blueCols: [0, 1],
        boldCols: [0, 1],
      },
      {
        cols: [
          "——《话・卷三　末世基督座谈纪要・第三部分》",
          "—The Word, Vol. 3. The Discourses of Christ of the Last Days. Part Three",
        ],
        blueCols: [0, 1],
      },
    ]);
    const tplDoc = await parseRichDocx(tplBytes);
    const scriptDoc = gridToScriptDocument("test.xlsx", [
      ["Line", "Character", "Chinese", "English（标you）", "Target Language"],
      ["1", "Title", "经历见证标题", "Testimony Title", "Titre du témoignage"],
      ["2", "A", "我读了一段神的话：", "I read a passage of God's words:", "J’ai lu un passage des paroles de Dieu :"],
    ]);

    const s2aRes = runScriptToArticle({
      langName: "法语",
      rule: frRule,
      templateDocx: tplDoc,
      scriptDoc,
      catalog: frCat,
    });
    const companionS2a = await exportGodWordsTrilingualDocx(s2aRes, frCat);
    expect(companionS2a).not.toBeNull();
    const parsedCompanion = await parseRichDocx(companionS2a!);
    expect(parsedCompanion.tableColumnCount).toBe(3);
    expect(parsedCompanion.rows.length).toBeGreaterThanOrEqual(3);
    expect(parsedCompanion.rows[1].cells[2].text).toContain("Phrase précédente.");
    expect(parsedCompanion.rows[1].cells[2].text).toContain("Dieu est juste envers chacun");
    expect(parsedCompanion.rows[1].cells[2].hasBlue).toBe(true);
    expect(parsedCompanion.rows[1].cells[2].hasBold).toBe(true);

    // Trilingual update also exports companion God's words .docx
    const oldTriBytes = await makeStyledDocx([
      { cols: ["经历见证标题", "Testimony Title", "Titre du témoignage"], blueCols: [0, 1, 2], boldCols: [0, 1, 2] },
      {
        cols: [
          "“神对每一个人都是公平的，只要人真心寻求真理，神就会开启带领人。”",
          "“God is fair to everyone; as long as people genuinely seek the truth, God will enlighten and guide them.”",
          "« Ancien texte »",
        ],
        blueCols: [0, 1, 2],
        boldCols: [0, 1, 2],
      },
      {
        cols: [
          "——《话・卷三　末世基督座谈纪要・第三部分》",
          "—The Word, Vol. 3. The Discourses of Christ of the Last Days. Part Three",
          "— La Parole, vol. 3",
        ],
        blueCols: [0, 1, 2],
      },
    ]);
    const tuRes = runTrilingualUpdate({
      mode: "scripture_only",
      langName: "法语",
      rule: frRule,
      oldTrilingualDocx: await parseRichDocx(oldTriBytes),
      catalog: frCat,
    });
    const companionTu = await exportGodWordsTrilingualDocx(tuRes, frCat);
    expect(companionTu).not.toBeNull();

    // Report-to-article MUST return null for companion God's words export
    const repRes = runReportToArticle({
      reportKind: "interview",
      langName: "法语",
      rule: frRule,
      hostGender: "female",
      zhEnDocx: tplDoc,
      scriptDoc,
      catalog: frCat,
    });
    expect(await exportGodWordsTrilingualDocx(repRes, frCat)).toBeNull();
  });

  it("runs per-language punctuation-doc regex cleanups & checks and sanitizes '否' in sentencePeriodChar", () => {
    expect(sanitizeSentencePeriodChar("否", ".")).toBe(".");
    expect(sanitizeSentencePeriodChar("是", ".")).toBe(".");
    expect(sanitizeSentencePeriodChar("։", ".")).toBe("։");
    expect(sanitizeSentencePeriodChar("။", ".")).toBe("။");

    // Spanish straight quotes + missing space after ':'
    const esRule = resolvePunctuationRule("西语");
    const esClean = applyLanguagePunctuationRegexCleanups(
      'Dios nos hace una pregunta:"¿Qué significa perseguir la verdad?"...',
      esRule,
    );
    expect(esClean.text).toBe("Dios nos hace una pregunta: “¿Qué significa perseguir la verdad?”…");

    // Romanian cedilla ş/ţ -> comma-below ș/ț
    const roRule = resolvePunctuationRule("罗马尼亚语");
    expect(applyLanguagePunctuationRegexCleanups("Şi mulţumesc lui Dumnezeu!", roRule).text).toBe(
      "Și mulțumesc lui Dumnezeu!",
    );

    // French Tout-Puissant + guillemet NBSP normalization
    const frRule = resolvePunctuationRule("法语");
    expect(applyLanguagePunctuationRegexCleanups("Dieu Tout Puissant\u00A0dit: \"Bonjour\"", frRule).text).toBe(
      "Dieu Tout-Puissant dit : « Bonjour »",
    );

    // Greek '?' -> ';' and '!».' -> '!»'
    const elRule = resolvePunctuationRule("希腊语");
    expect(applyLanguagePunctuationRegexCleanups("Τι είναι η αλήθεια? «Αμήν!». ", elRule).text.trim()).toBe(
      "Τι είναι η αλήθεια; «Αμήν!»",
    );

    // Nepali परमेश्वर ZWJ fix
    const neRule = resolvePunctuationRule("尼泊尔语");
    expect(applyLanguagePunctuationRegexCleanups("सर्वशक्तिमान् परमेश्वर भन्नुहुन्छ", neRule).text).toContain(
      "परमेश्‍वर",
    );

    // Check-only regex detection + manual regex line parser
    const issues = inspectTextWithLanguagePunctRegex("Unclosed «quote in French", frRule);
    expect(issues.length).toBeGreaterThan(0);

    const parsedManual = parseCustomRegexRulesFromManualLines(
      ["正则表达式", '1. 检查直引号：[""]', "2. 检查多余句点：\\.\\.(?!\\.)"],
      "fr",
    );
    expect(parsedManual.length).toBe(2);
  });

  it("handles Korean duplicate headers, 4 quote/citation rules & Bible ref localization", async () => {
    // 1. Disambiguates duplicate '韩文最终' (Chinese back-translation vs real Hangul) and skips '韩语拼音'
    const parsedScript = gridToScriptDocument("To视频组-058.xlsx", [
      ["Line", "Character", "Chinese", "English（标you）", "韩语拼音", "韩文最终", "韩文最终"],
      ["1", "A", "感谢神！", "Thank God!", "gam-sa-ham-ni-da", "中文回译列不应被选中", "하나님께 감사드립니다!"],
      ["2", "A", "阿们！", "Amen!", "a-men", "阿们回译", "아멘!"],
    ]);
    expect(parsedScript.rows[0].targetLanguage).toBe("하나님께 감사드립니다!");

    // 2. Korean Bible abbreviation localization
    expect(localizeBibleCitationFallback("（太 16:26）", "ko")).toBe("(마 16:26)");
    expect(localizeBibleCitationFallback("(2 Corinthians 4:17)", "ko")).toBe("(고후 4:17)");

    // 3. Korean 4 rules in script-to-article: no space before `(`, `, ` on consecutive quotes, curly `“...”` on uncited God's words & Bible verses
    const koRule = resolvePunctuationRule("韩语");
    const koCat = makeEmptyCatalog("韩语");
    koCat.godSaysText = "전능하신 하나님께서 말씀하셨습니다.";
    const docUrl = "https://docs.google.com/document/d/ko_1/edit";
    koCat.articles.push({
      zhBracketCite: "（《话・卷二　关于认识神・独一无二的神自己　二》）",
      zhSubtitleCite: "《话・卷二　关于认识神・独一无二的神自己　二》",
      zhTitle: "独一无二的神自己　二",
      enTitle: "God Himself, the Unique II",
      targetTitle: "유일무이한 하나님 자신 2",
      docUrl,
      targetCite: "―≪말씀≫ 제2권 하나님을 알아 감에 관하여ㆍ유일무이한 하나님 자신 2",
      targetBracketCite: "(≪말씀≫ 제2권 하나님을 알아 감에 관하여ㆍ유일무이한 하나님 자신 2)",
      targetSubtitleBandCite: "",
    });
    koCat.articleDocsCache.set(docUrl, [
      {
        chinese: "神对每一个真心寻求真理的人都是公平的。只要人愿意顺服神的主宰安排，就能获得真理生命。",
        english:
          "God is fair to everyone who genuinely seeks the truth. As long as people are willing to submit to God's orchestrations, they can gain truth and life.",
        target:
          "하나님은 진심으로 진리를 구하는 모든 사람에게 공평하다. 사람이 하나님의 주재와 안배에 순종하기만 하면 진리와 생명을 얻을 수 있다.",
      },
    ]);
    koCat.bibleEntries.push({
      chapterRef: "마 16:26",
      chinese: "人若赚得全世界，赔上自己的生命，有什么益处呢？",
      english: "For what is a man profited, if he shall gain the whole world, and lose his own soul?",
      targetText: "사람이 만일 온 천하를 얻고도 제 목숨을 잃으면 무엇이 유익하리요",
    });

    const tplBytes = await makeStyledDocx([
      { cols: ["经历见证标题", "Testimony Title"], blueCols: [0, 1], boldCols: [0, 1] },
      {
        cols: [
          "我想到神的话：“神对每一个真心寻求真理的人都是公平的。”（《话・卷二　关于认识神・独一无二的神自己　二》）“只要人愿意顺服神的主宰安排，就能获得真理生命。”（《话・卷二　关于认识神・独一无二的神自己　二》）还有经文：“人若赚得全世界，赔上自己的生命，有什么益处呢？”（太 16:26）",
          "I thought of God’s words: “God is fair to everyone who genuinely seeks the truth.” (The Word, Vol. 2. On Knowing God. God Himself, the Unique II) “As long as people are willing to submit to God’s orchestrations, they can gain truth and life.” (The Word, Vol. 2. On Knowing God. God Himself, the Unique II) And Scripture: “For what is a man profited, if he shall gain the whole world, and lose his own soul?” (Matt. 16:26)",
        ],
        colRuns: [
          [
            { text: "我想到神的话：" },
            { text: "“", blue: true },
            { text: "神对每一个真心寻求真理的人都是公平的。", blue: true, bold: true },
            { text: "”", blue: true },
            { text: "（《话・卷二　关于认识神・独一无二的神自己　二》）", blue: true, sz: 21 },
            { text: "“", blue: true },
            { text: "只要人愿意顺服神的主宰安排，就能获得真理生命。", blue: true, bold: true },
            { text: "”", blue: true },
            { text: "（《话・卷二　关于认识神・独一无二的神自己　二》）", blue: true, sz: 21 },
            { text: "还有经文：" },
            { text: "“", blue: true },
            { text: "人若赚得全世界，赔上自己的生命，有什么益处呢？", blue: true, bold: true },
            { text: "”", blue: true },
            { text: "（太 16:26）", blue: true, sz: 21 },
          ],
          [
            { text: "I thought of God’s words: " },
            { text: "“", blue: true },
            { text: "God is fair to everyone who genuinely seeks the truth.", blue: true, bold: true },
            { text: "” ", blue: true },
            { text: "(The Word, Vol. 2. On Knowing God. God Himself, the Unique II) ", blue: true, sz: 21 },
            { text: "“", blue: true },
            { text: "As long as people are willing to submit to God’s orchestrations, they can gain truth and life.", blue: true, bold: true },
            { text: "” ", blue: true },
            { text: "(The Word, Vol. 2. On Knowing God. God Himself, the Unique II) ", blue: true, sz: 21 },
            { text: "And Scripture: " },
            { text: "“", blue: true },
            { text: "For what is a man profited, if he shall gain the whole world, and lose his own soul?", blue: true, bold: true },
            { text: "” ", blue: true },
            { text: "(Matt. 16:26)", blue: true, sz: 21 },
          ],
        ],
      },
    ]);
    const koScript = gridToScriptDocument("ko.xlsx", [
      ["Line", "Character", "Chinese", "English", "韩文最终"],
      ["0", "Title", "经历见证标题", "Testimony Title", "간증 제목"],
      ["1", "A", "我想到神的话：", "I thought of God's words:", "저는 하나님의 말씀이 떠올랐습니다."],
      [
        "2",
        "A",
        "“神对每一个真心寻求真理的人都是公平的。”",
        '"God is fair to everyone who genuinely seeks the truth."',
        "“하나님은 진심으로 진리를 구하는 모든 사람에게 공평하다.”",
      ],
      [
        "3",
        "A",
        "“只要人愿意顺服神的主宰安排，就能获得真理生命。”",
        '"As long as people are willing to submit to God\'s orchestrations, they can gain truth and life."',
        "“사람이 하나님의 주재와 안배에 순종하기만 하면 진리와 생명을 얻을 수 있다.”",
      ],
      ["4", "A", "还有经文：", "And Scripture:", "그리고 성경 구절"],
      [
        "5",
        "A",
        "“人若赚得全世界，赔上自己的生命，有什么益处呢？”",
        '"For what is a man profited, if he shall gain the whole world, and lose his own soul?"',
        "“사람이 만일 온 천하를 얻고도 제 목숨을 잃으면 무엇이 유익하리요”",
      ],
    ]);
    const koRes = runScriptToArticle({
      langName: "韩语",
      rule: koRule,
      templateDocx: await parseRichDocx(tplBytes),
      scriptDoc: koScript,
      catalog: koCat,
    });
    const outKo = koRes.rows[1].targetAfter;
    expect(outKo).toContain("』(");
    expect(outKo).not.toContain("』 (");
    expect(outKo).toContain("), 『");
    expect(outKo).toContain("(마 16:26)");
    // Uncited God's words and Bible verse use curly “...” instead of 『...』
    expect(outKo).toContain("“사람이 만일 온 천하를 얻고도");
  });

  it("handles Croatian quotes & Vol.4 empty-zhTitle matching, Armenian ։ splitting, Ukrainian ?» & Vol.1 sub-collections, Vietnamese … vs (…), French literal Chinese crop, and German forbidAutoTruncate", async () => {
    // 1. Croatian quotes („...”) & Vol. 4 empty zhTitle ("无") matching
    const hrRule = resolvePunctuationRule("克罗地亚语");
    expect(hrRule.doubleOpen).toBe("„");
    expect(hrRule.doubleClose).toBe("”");
    const hrArticles = [
      {
        zhBracketCite: "（《话・卷四　揭露敌基督・第九条（三）》）",
        zhSubtitleCite: "《话・卷四　揭露敌基督・第九条（三）》",
        zhTitle: "无",
        enTitle: "Exposing Antichrists",
        targetTitle: "Deveti dio (III)",
        docUrl: "https://docs.google.com/document/d/hr_v4_9_3/edit",
        targetCite: "",
        targetBracketCite: "(Riječ, sv. 4., Razotkrivanje antikrista, Deveti dio (III))",
        targetSubtitleBandCite: "",
      },
      {
        zhBracketCite: "（《话・卷四　揭露敌基督・附篇四　总结敌基督的人性品质与性情实质（一）》）",
        zhSubtitleCite: "《话・卷四　揭露敌基督・附篇四　总结敌基督的人性品质与性情实质（一）》",
        zhTitle: "无",
        enTitle: "Exposing Antichrists",
        targetTitle: "Dodatak 4",
        docUrl: "https://docs.google.com/document/d/hr_v4_ex4/edit",
        targetCite: "",
        targetBracketCite: "(Riječ, sv. 4., Razotkrivanje antikrista, Dodatak 4)",
        targetSubtitleBandCite: "",
      },
    ];
    expect(
      findArticleInCatalog(
        hrArticles,
        "《话・卷四　揭露敌基督・第九条（三）》",
        "《话・卷四　揭露敌基督・第九条（三）》",
        "",
      )?.docUrl,
    ).toContain("hr_v4_9_3");

    // 2. Armenian `։` sentence splitting (never over-extracts preceding sentence) & single `։` after citation
    const hyCropped = cropTrilingualParagraphToQuoteBoundaries(
      "Առաջին նախադասությունը չի մեջբերվում։ Երկրորդ նախադասությունը ճշմարտության մասին է։",
      "First unquoted sentence. Second sentence of truth to quote.",
      "第一句不引用的话。第二句需要引用的真理话语。",
      "“Second sentence of truth to quote.”",
      "“第二句需要引用的真理话语。”",
    );
    expect(hyCropped.target).toBe("Երկրորդ նախադասությունը ճշմարտության մասին է։");

    // 3. Ukrainian standalone `?»` before citation (no stray `.`), Vol. 1 sub-collection guard, and sentence-initial inner quote `‘...’`
    const ukRule = resolvePunctuationRule("乌克兰语");
    const formattedUk = formatQuotedBlockLines(["«Хіба це не правильний шлях?»"], ukRule, true, true);
    expect(formattedUk[0]).toBe("«Хіба це не правильний шлях?»");

    const formattedUkInner = formatQuotedBlockLines(
      ["«“Гроші правлять світом” — це філософія сатани в кожному суспільстві.»"],
      ukRule,
      true,
      true,
    );
    expect(formattedUkInner[0]).toMatch(/^«‘Гроші правлять світом’/);

    const ukVol1 = [
      {
        zhBracketCite: "（《话・卷一　神的显现与作工・基督起初的发表・第十篇》）",
        zhSubtitleCite: "《话・卷一　神的显现与作工・基督起初的发表・第十篇》",
        zhTitle: "第十篇",
        enTitle: "Chapter 10",
        targetTitle: "Глава 10 (Висловлювання)",
        docUrl: "https://docs.google.com/document/d/uk_utterances_10/edit",
        targetCite: "",
        targetBracketCite: "",
        targetSubtitleBandCite: "",
      },
      {
        zhBracketCite: "（《话・卷一　神的显现与作工・神向全宇的发声・第十篇》）",
        zhSubtitleCite: "《话・卷一　神的显现与作工・神向全宇的发声・第十篇》",
        zhTitle: "第十篇",
        enTitle: "Chapter 10",
        targetTitle: "Глава 10 (Слова Бога до всього всесвіту)",
        docUrl: "https://docs.google.com/document/d/uk_universe_10/edit",
        targetCite: "",
        targetBracketCite: "",
        targetSubtitleBandCite: "",
      },
    ];
    expect(
      findArticleInCatalog(
        ukVol1,
        "《话・卷一　神的显现与作工・神向全宇的发声・第十篇》",
        "《话・卷一　神的显现与作工・神向全宇的发声・第十篇》",
        "The Word, Vol. 1. The Appearance and Work of God. God's Words to the Entire Universe, Chapter 10",
      )?.docUrl,
    ).toContain("uk_universe_10");

    // 4. Vietnamese ellipsis (`…` mid-quote vs `(…)` for standalone 12-dot paragraph)
    const viRule = resolvePunctuationRule("越南语");
    expect(viRule.ellipsis).toBe("…");
    expect(resolveStandalone12DotEllipsis(viRule)).toBe("(…)");

    // 5. French literal Chinese sentence window overrides non-literal English guess
    const frCropped = cropTrilingualParagraphToQuoteBoundaries(
      "Première phrase sur les parents. Deuxième phrase les enfants ont leur propre trajectoire. Troisième phrase n’imposez pas le contrôle. Quatrième fin non liée.",
      "First sentence about parents. Second sentence children have their own path. Third sentence do not force control over them. Fourth unrelated ending.",
      "第一句父母的期望。第二句儿女有自己的人生轨迹。第三句不要强加控制，这完全是败坏性情。第四句无关的结尾。",
      "“First sentence about parents. … Third sentence do not impose your will upon them.”",
      "“第一句父母的期望。……第三句不要强加控制，这完全是败坏性情。”",
    );
    expect(frCropped.target).not.toContain("Quatrième fin");
    expect(frCropped.target).toContain("Première phrase");
    expect(frCropped.target).toContain("Troisième phrase");

    // 6. German `forbidAutoTruncate` keeps complete original sentence + generates truncation comment + period after `(Das Wort, ...).`
    const deRule = resolvePunctuationRule("德语");
    const deCat = makeEmptyCatalog("德语");
    const deUrl = "https://docs.google.com/document/d/de_1/edit";
    deCat.articles.push({
      zhBracketCite: "（《话・卷五　带领工人的职责・七》）",
      zhSubtitleCite: "《话・卷五　带领工人的职责・七》",
      zhTitle: "带领工人的职责（七）",
      enTitle: "The Responsibilities of Leaders and Workers (7)",
      targetTitle: "Die Pflichten von Leitern und Arbeitern (7)",
      docUrl: deUrl,
      targetCite: "– Das Wort, Bd. 5",
      targetBracketCite: "(Das Wort, Bd. 5, Die Pflichten von Leitern und Arbeitern (7))",
      targetSubtitleBandCite: "",
    });
    deCat.articleDocsCache.set(deUrl, [
      {
        chinese: "如果明知是假带领还不揭露，这就是包庇假带领，更是背叛神的行为。",
        english:
          "If you clearly know someone is a false leader and still do not expose them, this is shielding a false leader, and even more so betraying God.",
        target:
          "Wenn man genau weiß, dass jemand ein falscher Leiter ist, ihn aber dennoch nicht entlarvt, dann schützt man einen falschen Leiter und verrät Gott.",
      },
    ]);
    const deTpl = await parseRichDocx(
      await makeStyledDocx([
        { cols: ["包庇假带领的后果", "The Consequences of Shielding a False Leader"], blueCols: [0, 1], boldCols: [0, 1] },
        {
          cols: [
            "我看到神的话说：“这就是包庇假带领，更是背叛神的行为。”（《话・卷五　带领工人的职责・七》）",
            "I saw God’s words say: “this is shielding a false leader, and even more so betraying God.” (The Word, Vol. 5. The Responsibilities of Leaders and Workers (7))",
          ],
          colRuns: [
            [
              { text: "我看到神的话说：" },
              { text: "“", blue: true },
              { text: "这就是包庇假带领，更是背叛神的行为。", blue: true, bold: true },
              { text: "”", blue: true },
              { text: "（《话・卷五　带领工人的职责・七》）", blue: true, sz: 21 },
            ],
            [
              { text: "I saw God’s words say: " },
              { text: "“", blue: true },
              { text: "this is shielding a false leader, and even more so betraying God.", blue: true, bold: true },
              { text: "” ", blue: true },
              { text: "(The Word, Vol. 5. The Responsibilities of Leaders and Workers (7))", blue: true, sz: 21 },
            ],
          ],
        },
      ]),
    );
    const deScript = gridToScriptDocument("de.xlsx", [
      ["Line", "Character", "Chinese", "English", "Target Language"],
      ["0", "Title", "包庇假带领的后果", "The Consequences of Shielding a False Leader", "Die Folgen"],
      ["1", "A", "我看到神的话说：", "I saw God's words say:", "Ich sah Gottes Worte sagen:"],
      [
        "2",
        "A",
        "“这就是包庇假带领，更是背叛神的行为。”",
        '"this is shielding a false leader, and even more so betraying God."',
        "„dann schützt man einen falschen Leiter und verrät Gott.“",
      ],
    ]);
    const deRes = runScriptToArticle({
      langName: "德语",
      rule: deRule,
      templateDocx: deTpl,
      scriptDoc: deScript,
      catalog: deCat,
    });
    // Must retain complete sentence starting with "Wenn man genau weiß..." + period after citation + truncation comment
    expect(deRes.rows[1].targetAfter).toContain("Wenn man genau weiß");
    expect(deRes.rows[1].targetAfter).toContain("(Das Wort, Bd. 5, Die Pflichten von Leitern und Arbeitern (7)).");
    expect(deRes.rows[1].comment).toContain("保留整句不自动截取");
  });

  it("handles Dutch report speaker tags, Col 2 English dialogue sync (preserving timestamps & speaker tags), and title indent removal", async () => {
    const nlRule = resolvePunctuationRule("荷兰语");
    const zhEnBytes = await makeStyledDocx([
      {
        cols: [
          "中国重庆一个月抓捕248名基督徒　2人被迫害致死",
          "248 Christians Arrested in One Month in Chongqing, China; 2 Persecuted to Death",
        ],
        boldCols: [0, 1],
        firstLineIndentTwips: 480,
      },
      {
        cols: [
          "【主持人】观众朋友，大家好！我是吴涵。",
          "Host: Hello, viewers! I’m Wu Han.",
        ],
        blueCols: [1],
        boldCols: [1],
      },
      {
        cols: [
          "【林母】社区书记对他说：“你妻子在厕所上吊身亡。”",
          "[00:05:03] Lin’s Mother: The Party secretary told him, “Your wife died.”",
        ],
        colRuns: [
          [{ text: "【林母】社区书记对他说：“你妻子在厕所上吊身亡。”" }],
          [
            { text: "[00:05:03] " },
            { text: "Lin’s Mother: ", blue: true, bold: true },
            { text: "The Party secretary told him, “Your wife died.”" },
          ],
        ],
      },
    ]);
    const scriptDoc = gridToScriptDocument("nl37.xlsx", [
      ["Line", "Character", "Chinese", "English（标you）", "Target Language", "字幕备注"],
      [
        "1",
        "Title Ⅲ",
        "中国重庆一个月抓捕248名基督徒　2人被迫害致死",
        "248 Christians Arrested in One Month in Chongqing, China; 2 Persecuted to Death",
        "248 christenen gearresteerd in één maand in Chongqing, China",
        "",
      ],
      ["2", "Host (M)", "观众朋友，大家好！我是吴涵。", "Hello, viewers! I'm Wu Han.", "Hallo kijkers! Ik ben Wu Han.", ""],
      ["3", "Lin's Father (M)", "是。", "Yes.", "Ja.", "不出字幕"],
      [
        "4",
        "Lin's Mother (F)",
        "社区书记对他说：“你妻子在厕所上吊身亡。”",
        'The Party secretary told him, "Your(s) wife hanged herself in the restroom."',
        'De partijsecretaris zei tegen hem: "Je vrouw heeft zich opgehangen in het toilet."',
        "",
      ],
    ]);

    const nlRes = runReportToArticle({
      reportKind: "persecution",
      langName: "荷兰语",
      rule: nlRule,
      hostGender: "auto",
      zhEnDocx: await parseRichDocx(zhEnBytes),
      scriptDoc,
    });

    // 1. Male host detected -> Presentator:
    expect(nlRes.rows[1].targetAfter).toMatch(/^Presentator:/);
    // 2. Family speaker localized -> Moeder van Lin:, backchannel "Ja." omitted, curly quotes + period inside full sentence quote
    expect(nlRes.rows[2].targetAfter).toMatch(/^Moeder van Lin:/);
    expect(nlRes.rows[2].targetAfter).not.toContain("Ja.");
    expect(nlRes.rows[2].targetAfter).toContain("“Je vrouw heeft zich opgehangen in het toilet.”");
    // 3. Col 2 English dialogue synced with latest script wording (stripping (s)), while preserving "[00:05:03] Lin’s Mother: "!
    expect(nlRes.rows[2].englishAfter).toBe(
      "[00:05:03] Lin’s Mother: The Party secretary told him, “Your wife hanged herself in the restroom.”",
    );
    // 4. Title row has `<w:ind>` stripped on .docx export!
    const exportedBytes = await exportWorkflowResultToDocx(nlRes);
    const entries = await unzipEntries(exportedBytes);
    const docXml = new TextDecoder().decode(entries.get("word/document.xml")!);
    const firstTrXml = /<w:tr\b[\s\S]*?<\/w:tr>/.exec(docXml)?.[0] ?? "";
    expect(firstTrXml).not.toContain("w:firstLine");
  });

  it("enforces Hmong Col 3 extraction with parenthesized （《话...》） citation and universal hymn rule (skip 经历诗歌, extract 神话诗歌 from single-article docs)", async () => {
    const hmnRule = resolvePunctuationRule("苗语");
    const hmnCat = makeEmptyCatalog("苗语");
    hmnCat.godSaysText = "Tus Tswv Muaj Hwj Chim Loj Kawg Nkaus hais tias:";
    const hmnUrl = "https://docs.google.com/document/d/hmn_1/edit";
    hmnCat.articles.push({
      zhBracketCite: "（《话・卷一　神的显现与作工・叹息的声音》）",
      zhSubtitleCite: "《话・卷一　神的显现与作工・叹息的声音》",
      zhTitle: "叹息的声音",
      enTitle: "The Sighing of the Almighty",
      targetTitle: "Tus Muaj Hwj Chim Loj Kawg Nkaus Lub Suab Nyuaj Siab",
      docUrl: hmnUrl,
      targetCite: "—Txoj Lus, Ntim 1",
      targetBracketCite:
        "(Txoj Lus, Ntim 1. Vajtswv Qhov Kev Tshwm Sim thiab Kev Ua Hauj Lwm. Tus Muaj Hwj Chim Loj Kawg Nkaus Lub Suab Nyuaj Siab)",
      targetSubtitleBandCite: "",
    });
    hmnCat.articleDocsCache.set(hmnUrl, [
      {
        chinese: "全能者怜悯这些受苦至深的人，同时又厌烦这些根本就没有知觉的人。",
        english:
          "The Almighty has mercy on these people who have suffered deeply; at the same time, He is fed up with these people who lack consciousness.",
        target:
          "Tus Muaj Hwj Chim Loj Kawg Nkaus hlub tshua cov neeg uas raug kev txom nyemខ្លាំង no, tib lub sij hawm Nws kuj dhuav cov neeg tsis muaj kev nco qab no.",
      },
    ]);
    hmnCat.hymns.push({
      zhTitle: "神真实的爱",
      enTitle: "God's True Love",
      targetTitle: "Vajtswv Txoj Kev Hlub Tseeb",
      lines: [
        {
          chinese: "这是经历诗歌的第一句歌词。",
          english: "This is the first lyric line of an experience hymn.",
          target: "OLD_HYMN_BOOK_LINE_THAT_MUST_NEVER_BE_EXTRACTED",
        },
      ],
    });

    const fellowshipBytes = await makeStyledDocx([
      { cols: ["讲道交通标题", "Fellowship Title"], boldCols: [0, 1] },
      {
        cols: [
          "弟兄姊妹读了全能神说：“全能者怜悯这些受苦至深的人，同时又厌烦这些根本就没有知觉的人。”（《话・卷一　神的显现与作工・叹息的声音》）都很受感动。",
          "Brothers and sisters read Almighty God says: “The Almighty has mercy on these people who have suffered deeply; at the same time, He is fed up with these people who lack consciousness.” (The Word, Vol. 1. The Appearance and Work of God. The Sighing of the Almighty) and were moved.",
        ],
      },
      {
        cols: ["诗歌《神真实的爱》", "Hymn “God’s True Love”"],
        blueCols: [0, 1],
        boldCols: [0, 1],
      },
      {
        cols: ["这是经历诗歌的第一句歌词。", "This is the first lyric line of an experience hymn."],
        blueCols: [0, 1],
      },
      {
        cols: ["——《跟随羔羊唱新歌》", "—Follow the Lamb and Sing New Songs"],
        blueCols: [0, 1],
      },
      {
        cols: [
          "全能者怜悯这些受苦至深的人，同时又厌烦这些根本就没有知觉的人。",
          "The Almighty has mercy on these people who have suffered deeply; at the same time, He is fed up with these people who lack consciousness.",
        ],
        blueCols: [0, 1],
        boldCols: [0, 1],
      },
      {
        cols: ["——《话・卷一　神的显现与作工・叹息的声音》", "—The Word, Vol. 1. The Sighing of the Almighty"],
        blueCols: [0, 1],
      },
    ]);

    const res = runExtractScriptureDoc({
      mode: "fellowship_doc",
      placementMode: "column3",
      langName: "苗语",
      rule: hmnRule,
      baseDocx: await parseRichDocx(fellowshipBytes),
      catalog: hmnCat,
    });

    // Row 1: Inline God's words with parenthesized （《话...》） extracted to Col 3 with quotes, blue+bold runs, and trailing period after citation!
    expect(res.rows[1].targetAfter).toContain("“Tus Muaj Hwj Chim Loj Kawg Nkaus hlub tshua");
    expect(res.rows[1].targetAfter).toMatch(/\)\.\s*$/);
    expect(res.rows[1].targetRuns?.some((r) => r.color === "0000FF" && r.bold)).toBe(true);

    // Row 2: Hymn title matched from hymn directory in blue+bold
    expect(res.rows[2].targetAfter).toContain("Vajtswv Txoj Kev Hlub Tseeb");

    // Row 3: Experience hymn (`经历诗歌`, cited from 《跟随羔羊唱新歌》) MUST be skipped (empty Col 3, NEVER old hymn book or English!)
    expect(res.rows[3].status).toBe("skipped");
    expect(res.rows[3].targetAfter).toBe("");

    // Row 5: God's words hymn (`神话诗歌`, cited from 《话・...》) extracted from single-article God's words manuscript!
    expect(res.rows[5].status).toBe("matched");
    expect(res.rows[5].targetAfter).toContain("Tus Muaj Hwj Chim Loj Kawg Nkaus hlub tshua");
  });

  it("aligns Part-Merge Col 3 blue & bold styles deterministically from English Col 2 (including Polish „...” quotes and speaker prefixes)", async () => {
    const xmlStr =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl>` +
      // Row 1: Only "Stephen:" is blue+bold in English; human speech quote “Show the brothers...” is plain black -> Polish quote MUST have false blue cleared!
      `<w:tr>` +
      `<w:tc><w:p><w:r><w:t>【斯蒂芬】姊妹们说：“给弟兄们展示一下。”</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p>` +
      `<w:r><w:rPr><w:b/><w:color w:val="0000FF"/></w:rPr><w:t>Stephen:</w:t></w:r>` +
      `<w:r><w:t xml:space="preserve"> The sisters would say, “Show the brothers how it’s done.”</w:t></w:r>` +
      `</w:p></w:tc>` +
      `<w:tc><w:p>` +
      `<w:r><w:rPr><w:b/><w:color w:val="0000FF"/></w:rPr><w:t>Stephen:</w:t></w:r>` +
      `<w:r><w:t xml:space="preserve"> Siostry mówiły: </w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/></w:rPr><w:t>„Pokaż braciom, jak to się robi”</w:t></w:r>` +
      `<w:r><w:t>.</w:t></w:r>` +
      `</w:p></w:tc>` +
      `</w:tr>` +
      // Row 2: Quoted hymn title “Are You Aware of Your Mission?” is blue non-bold in English -> Polish „Czy jesteś świadomy swojej misji?” becomes blue non-bold!
      `<w:tr>` +
      `<w:tc><w:p><w:r><w:t>去年那首《你知道你的使命吗》</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p>` +
      `<w:r><w:t xml:space="preserve">Last year’s hymn, </w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/></w:rPr><w:t>“Are You Aware of Your Mission?”</w:t></w:r>` +
      `<w:r><w:t xml:space="preserve">, moved everyone.</w:t></w:r>` +
      `</w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Ubiegłoroczny hymn „Czy jesteś świadomy swojej misji?” poruszył wszystkich.</w:t></w:r></w:p></w:tc>` +
      `</w:tr>` +
      `</w:tbl></w:body></w:document>`;

    const root = parseSafeOoxml(new TextEncoder().encode(xmlStr));
    const tbl = findAllDescendants(root, "tbl")[0];
    const stats = await syncTableCol3BlueRedBold({
      tbl,
      langCode: "pl",
      enableAiCol3: false,
      syncRed: false,
    });
    expect(stats.tier1Synced).toBe(2);

    const trs = childElements(tbl, "tr");
    // Row 1 Col 3: only "Stephen:" has 0000FF; human quote is black
    const r1Col3Runs = findAllDescendants(childElements(trs[0], "tc")[2], "r");
    const r1BlueText = r1Col3Runs
      .filter((r) => findAllDescendants(r, "color").some((c) => c.attrs.some((a) => a[1] === "0000FF")))
      .map((r) => findAllDescendants(r, "t").map((t) => (t.children[0] as { text?: string })?.text ?? "").join(""))
      .join("");
    expect(r1BlueText.trim()).toBe("Stephen:");

    // Row 2 Col 3: Polish „Czy jesteś świadomy swojej misji?” is blue and NOT bold
    const r2Col3Runs = findAllDescendants(childElements(trs[1], "tc")[2], "r");
    const r2BlueRuns = r2Col3Runs.filter((r) =>
      findAllDescendants(r, "color").some((c) => c.attrs.some((a) => a[1] === "0000FF")),
    );
    const r2BlueText = r2BlueRuns
      .map((r) => findAllDescendants(r, "t").map((t) => (t.children[0] as { text?: string })?.text ?? "").join(""))
      .join("");
    expect(r2BlueText).toBe("„Czy jesteś świadomy swojej misji?”");
    const r2AnyBold = r2BlueRuns.some((r) => findAllDescendants(r, "b").length > 0);
    expect(r2AnyBold).toBe(false);
  });
});

describe.skipIf(!HAS_ROUND2_SAMPLES)("2026-12-23 Round 2 Real Attachment End-to-End Verification", () => {
  it("verifies Greek #22 report: Παρουσιαστής:, Ιντράνι: (never Η:), zero R93+ row drift, and blue+bold God's words", async () => {
    const xlsxBytes = new Uint8Array(
      fs.readFileSync(path.join(ROUND2_ATT_DIR, "21-腊语-22《专访印度连锁学校原董事因德拉妮・阿拉》20261221 的副本.xlsx")),
    );
    const docxBytes = new Uint8Array(
      fs.readFileSync(path.join(ROUND2_ATT_DIR, "中英X_22_专访印度连锁学校原董事因德拉妮・阿拉_20261222.docx")),
    );
    const sheets = await readXlsxAllSheets(xlsxBytes);
    const mainSheet = sheets.find((s) => /script/i.test(s.name)) ?? sheets[0];
    const scriptDoc = gridToScriptDocument("21-腊语-22.xlsx", mainSheet.rows, sheets.map((s) => s.name), mainSheet.name);
    const zhEnDocx = await parseRichDocx(docxBytes);
    const elRule = resolvePunctuationRule("希腊语");

    const res = runReportToArticle({
      reportKind: "interview",
      langName: "希腊语",
      rule: elRule,
      hostGender: "auto",
      zhEnDocx,
      scriptDoc,
      companionSheets: sheets,
    });

    // R4 (0-indexed 3): Male host Joseph -> Παρουσιαστής:
    expect(res.rows[3].targetAfter).toMatch(/^Παρουσιαστής:/);
    // R7 (0-indexed 6): Indrani -> Ιντράνι: (NEVER Η:!)
    expect(res.rows[6].targetAfter).toMatch(/^Ιντράνι:/);
    expect(res.rows[6].targetAfter).not.toMatch(/^Η:/);
    // R93 (0-indexed 92): "四、全能神的说话与作工..." does NOT steal R94's dialogue!
    expect(res.rows[92].targetAfter).toBe("");
    expect(res.rows[93].targetAfter).toContain("Ναι.");
    expect(res.rows[95].targetAfter).toContain("Όσο μεγάλες κι αν είναι οι βλέψεις");
    // R96 (0-indexed 95): God's words runs are blue+bold!
    expect(res.rows[95].targetRuns?.some((r) => r.color === "0000FF" && r.bold)).toBe(true);
  });

  it("verifies Burmese #37 report: အစီအစဉ်မှူး- hyphen prefix, Caption speaker names, 不出字幕 backchannel removal, and (ဟုတ်တယ်။) parenthetical interjection", async () => {
    const xlsxBytes = new Uint8Array(
      fs.readFileSync(path.join(ROUND2_ATT_DIR, "23-缅语-37《中国重庆一个月抓捕248名基督徒　2人被迫害致死》20261221.xlsx")),
    );
    const docxBytes = new Uint8Array(
      fs.readFileSync(path.join(ROUND2_ATT_DIR, "中英X_37_中国重庆一个月抓捕248名基督徒2人被迫害致死_20261221.docx")),
    );
    const sheets = await readXlsxAllSheets(xlsxBytes);
    const mainSheet = sheets.find((s) => /^script$/i.test(s.name)) ?? sheets[0];
    const scriptDoc = gridToScriptDocument("23-缅语-37.xlsx", mainSheet.rows, sheets.map((s) => s.name), mainSheet.name);
    const zhEnDocx = await parseRichDocx(docxBytes);
    const myRule = resolvePunctuationRule("缅甸语");

    const res = runReportToArticle({
      reportKind: "persecution",
      langName: "缅甸语",
      rule: myRule,
      hostGender: "auto",
      zhEnDocx,
      scriptDoc,
      companionSheets: sheets,
    });

    // R2 (0-indexed 1): Host uses Burmese hyphen `အစီအစဉ်မှူး-` (never colon `:`)
    expect(res.rows[1].targetAfter).toMatch(/^အစီအစဉ်မှူး-/);
    expect(res.rows[1].targetAfter).not.toMatch(/^Host:/);
    // R5 (0-indexed 4): Lin's Mother localized from Caption `လင်ရှင်းချီရဲ့ မိဘများ` -> `လင်ရှင်းချီရဲ့ မိခင်-`
    expect(res.rows[4].targetAfter).toMatch(/^လင်ရှင်းချီရဲ့ မိခင်-/);
    // R13 (0-indexed 12): Parenthesized interjection `（是。）` -> `(ဟုတ်တယ်။)`
    expect(res.rows[12].targetAfter).toContain("(ဟုတ်တယ်။)");
    // R24 (0-indexed 23): Wang Fang (pseudonym stripped from Caption `ဝမ်ဖန်း (နာမည်လွှဲ)`) -> `ဝမ်ဖန်း-`
    expect(res.rows[23].targetAfter).toMatch(/^ဝမ်ဖန်း-/);
  });

  it("verifies Spanish & Thai #45 reports: curly quotes, inline bracketed citations, Cocup: speaker prefix, Youtube时间点标题 บทนำ, and Thai 36/32/28 font sizes", async () => {
    const zhEnDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "中英X_45_2027年《赞美之声》元旦综艺汇演特别报道（上）_20261220.docx"))),
    );

    // Spanish #45
    const esSheets = await readXlsxAllSheets(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "24-美西语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261219.xlsx"))),
    );
    const esMain = esSheets.find((s) => /^script/i.test(s.name)) ?? esSheets[0];
    const esRes = runReportToArticle({
      reportKind: "church_life",
      langName: "西语",
      rule: resolvePunctuationRule("西语"),
      hostGender: "auto",
      zhEnDocx,
      scriptDoc: gridToScriptDocument("es45.xlsx", esMain.rows, esSheets.map((s) => s.name), esMain.name),
      companionSheets: esSheets,
    });
    expect(esRes.rows[0].targetAfter).toContain("“Voces de alabanza”");
    expect(esRes.rows[10].targetAfter).toContain("(La Palabra, Vol. VI");
    expect(esRes.rows[64].targetAfter).toMatch(/^Cocup:/);

    // Thai #45
    const thSheets = await readXlsxAllSheets(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "29-泰语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261220.xlsx"))),
    );
    const thMain =
      thSheets.find((s) => /^script/i.test(s.name)) ??
      thSheets.find((s) => !/^(?:intro|youtube)/i.test(s.name)) ??
      thSheets[0];
    const thRes = runReportToArticle({
      reportKind: "church_life",
      langName: "泰语",
      rule: resolvePunctuationRule("泰语"),
      hostGender: "auto",
      zhEnDocx,
      scriptDoc: gridToScriptDocument("th45.xlsx", thMain.rows, thSheets.map((s) => s.name), thMain.name),
      companionSheets: thSheets,
    });
    // R2 (0-indexed 1): 主播导语 / Introduction -> บทนำ
    expect(thRes.rows[1].targetAfter).toBe("บทนำ");
    // Exported Thai .docx uses 36 (18pt title) and 32 (16pt body)
    const thOutBytes = await exportWorkflowResultToDocx(thRes);
    const thEntries = await unzipEntries(thOutBytes);
    const thXml = new TextDecoder().decode(thEntries.get("word/document.xml")!);
    expect(thXml).toContain('w:sz w:val="36"');
    expect(thXml).toContain('w:sz w:val="32"');
  });

  it("verifies Croatian #28 【缺翻译】 trilingual update: picks 通读定稿, fills Croatian author row without stealing dialogue, and updates dialogue without drift", async () => {
    const oldDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "【缺翻译】中英克_台前九_28_我能够坦然面对死亡了_20260324.docx"))),
    );
    const baseDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "中英X_台前九_28_我能够坦然面对死亡了_20260910.docx"))),
    );
    const hrSheets = await readXlsxAllSheets(
      new Uint8Array(fs.readFileSync(path.join(ROUND2_ATT_DIR, "45-克罗地亚-017《我能够坦然面对死亡了》20260223 的副本.xlsx"))),
    );
    const hrMain = hrSheets.find((s) => /分行稿|script/i.test(s.name)) ?? hrSheets[0];
    const hrScript = gridToScriptDocument("hr28.xlsx", hrMain.rows, hrSheets.map((s) => s.name), hrMain.name);

    const res = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      columnScope: "zh_en_target",
      langName: "克罗地亚语",
      rule: resolvePunctuationRule("克罗地亚语"),
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: baseDocx,
      newScriptDoc: hrScript,
    });

    // Author row (row 1) matches Croatian author "Li Rui, Kina" and never steals dialogue line 1!
    expect(res.rows[1].semantic).toBe("author");
    expect(res.rows[1].targetAfter).toBe("Li Rui, Kina");
    // Dialogue row 2 aligns cleanly to actual first dialogue paragraph
    expect(res.rows[2].targetAfter.length).toBeGreaterThan(20);
  });
});
