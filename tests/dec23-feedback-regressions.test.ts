import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { runWithAbortAndHeartbeat } from "../src/ai/excerpt-extractor";
import type { LanguageCatalog } from "../src/catalog/catalog-types";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import {
  buildEnglishCatalogFromHtmlData,
  decodeWordHtmlBytes,
  parseWordHtmlCompilation,
  stripEnglishPluralMarkers,
} from "../src/catalog/local-en-html-library";
import { applyLanguageSpecialCleanup } from "../src/catalog/special-rules";
import { parseRichDocx } from "../src/docx/docx-model";
import { buildUpdatedDocx } from "../src/docx/docx-writer";
import { gridToScriptDocument, readCsvGrid, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { unzipEntries } from "../src/docx/zip-codec";
import { findArticleInCatalog } from "../src/engine/text-matcher";
import { buildPairedBatchJobs, type RawBatchCandidateFile } from "../src/workflows/batch-pairing";
import { runExtractScriptureDoc, runExtractScriptureYtb } from "../src/workflows/extract-scripture";
import { runReportToArticle } from "../src/workflows/report-to-article";
import { runScriptToArticle } from "../src/workflows/script-to-article";
import {
  exportWorkflowResultToDocx,
  exportWorkflowTrackChangesDiffDocx,
} from "../src/workflows/shared-helpers";
import { runTrilingualUpdate } from "../src/workflows/trilingual-update";

const DEC23_DIR = path.resolve(__dirname, "..", "..", "2026年12月23日");
const HAS_DEC23_SAMPLES = fs.existsSync(DEC23_DIR);
const EN_HTML_DIR = path.join(DEC23_DIR, "《话在肉身显现》最新稿");
const HAS_EN_HTML_DIR = fs.existsSync(EN_HTML_DIR);

async function makeSimpleDocxFromRows(
  rows: Array<[string, string, string?]>,
  blueRows: Set<number> = new Set(),
): Promise<Uint8Array> {
  // Load any small valid template or build via XML
  const escXml = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const colCount = rows.some((r) => r[2] !== undefined) ? 3 : 2;
  const trs = rows
    .map((cells, ri) => {
      const isB = blueRows.has(ri);
      const rPr = isB ? `<w:rPr><w:b/><w:color w:val="0000FF"/><w:sz w:val="24"/></w:rPr>` : `<w:rPr><w:sz w:val="24"/></w:rPr>`;
      const cols = Array.from({ length: colCount }, (_, ci) => cells[ci] ?? "");
      const tcs = cols
        .map(
          (txt) =>
            `<w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr><w:p><w:r>${rPr}<w:t xml:space="preserve">${escXml(txt)}</w:t></w:r></w:p></w:tc>`,
        )
        .join("");
      return `<w:tr>${tcs}</w:tr>`;
    })
    .join("");

  const docXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:body><w:tbl><w:tblGrid>${Array.from({ length: colCount }, () => `<w:gridCol w:w="4800"/>`).join("")}</w:tblGrid>${trs}</w:tbl></w:body>` +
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

  const { packZipEntries } = await import("../src/docx/zip-codec");
  const enc = new TextEncoder();
  const entries = new Map<string, Uint8Array>([
    ["[Content_Types].xml", enc.encode(ctXml)],
    ["_rels/.rels", enc.encode(rootRels)],
    ["word/_rels/document.xml.rels", enc.encode(docRels)],
    ["word/document.xml", enc.encode(docXml)],
  ]);
  return packZipEntries(entries);
}

describe("2026-12-23 User Feedback Regressions & New Capabilities", () => {
  it("strips English (s) and (pl) markers cleanly in both local HTML parser and English special rules", () => {
    expect(
      stripEnglishPluralMarkers(
        "What you(pl) pursue is wrong; You(s) should examine your(s) heart and submit yourself(s) and yourselves(pl) to God.",
      ),
    ).toBe(
      "What you pursue is wrong; You should examine your heart and submit yourself and yourselves to God.",
    );
    expect(applyLanguageSpecialCleanup('God says: "Do you(s) understand what you(pl) must do?"', "en")).toBe(
      "God says: “Do you understand what you must do?”",
    );
  });

  it("pairs multi-file batch folders by title/episode accurately and supports AbortController cancellation", async () => {
    const sampleFiles: RawBatchCandidateFile[] = [
      {
        id: "1",
        fileName: "旧中英越_台前九_39_为何我不能坦然接受本分_20260416.docx",
        parentDir: "C:/batch",
        ext: ".docx",
      },
      {
        id: "2",
        fileName: "中英X_台前九_39_为何我不能坦然接受本分_20260726.docx",
        parentDir: "C:/batch",
        ext: ".docx",
      },
      {
        id: "3",
        fileName: "28-越语-014《为何我不能坦然接受本分》20260305 的副本.xlsx",
        parentDir: "C:/batch",
        ext: ".xlsx",
      },
    ];

    const tuJobs = buildPairedBatchJobs(sampleFiles, {
      workflowId: "trilingual-update",
      tuColumnScope: "zh_en_target",
      tuMode: "dialogue_and_scripture",
    });
    expect(tuJobs).toHaveLength(1);
    expect(tuJobs[0].detectedLangName).toBe("越南语");
    expect(tuJobs[0].oldDocxFile?.fileName).toContain("旧中英越");
    expect(tuJobs[0].baseDocxFile?.fileName).toContain("中英X");
    expect(tuJobs[0].scriptFile?.fileName).toContain("28-越语");

    // 1 base docx + 2 language scripts (Spanish & Thai #45) -> creates 2 paired report jobs!
    const repFiles: RawBatchCandidateFile[] = [
      {
        id: "r1",
        fileName: "中英X_45_2027年《赞美之声》元旦综艺汇演特别报道（上）_20261220.docx",
        parentDir: "C:/rep",
        ext: ".docx",
      },
      {
        id: "r2",
        fileName: "24-美西语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261219.csv",
        parentDir: "C:/rep",
        ext: ".csv",
      },
      {
        id: "r3",
        fileName: "29-泰语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261220.csv",
        parentDir: "C:/rep",
        ext: ".csv",
      },
    ];
    const repJobs = buildPairedBatchJobs(repFiles, { workflowId: "report-to-article" });
    expect(repJobs).toHaveLength(2);
    expect(repJobs.map((j) => j.detectedLangName)).toEqual(["西语", "泰语"]);
    expect(repJobs.every((j) => Boolean(j.baseDocxFile && j.scriptFile))).toBe(true);

    // AbortController immediate cancellation test
    const ctrl = new AbortController();
    setTimeout(() => ctrl.abort(), 15);
    await expect(
      runWithAbortAndHeartbeat(
        () => new Promise<string>((resolve) => setTimeout(() => resolve("late"), 5000)),
        { signal: ctrl.signal, waitLabel: "测试模型" },
      ),
    ).rejects.toThrow("任务已手动停止");
  });

  it("preserves long mid-quote parenthetical human responses (Tagalog 71 chars) and trailing human testimony, and exports Word Track Changes _对比稿.docx", async () => {
    const tlRule = resolvePunctuationRule("菲律宾语");
    const baseBytes = await makeSimpleDocxFromRows([
      ["测试标题", "Test Title", "Pamagat"],
      ["正文占位", "Body placeholder", "Placeholder"],
    ]);
    const baseParsed = await parseRichDocx(baseBytes);

    // Build a mixed cell on rowIndex 1 (since rowIndex 0 is always the article title!) with opening human intro + God's words containing a 71-char parenthetical response + inline citation + trailing human testimony!
    const longResp = "(Hindi, dapat positibo itong harapin ng mga tao at sila ay magpasakop.)";
    const updatedDocxBytes = await buildUpdatedDocx(baseParsed, [
      {
        rowIndex: 1,
        col0: {
          runs: [
            { text: "开头人话。神说：", szHalfPt: 24, font: "宋体" },
            { text: "“", color: "0000FF", szHalfPt: 24, font: "宋体" },
            { text: "神摆布的环境人该反抗吗？", color: "0000FF", bold: true, szHalfPt: 24, font: "宋体" },
            { text: "（不该，人应该积极面对顺服下来。）", color: "0000FF", bold: false, szHalfPt: 24, font: "宋体" },
            { text: "这才是有理智的人", color: "0000FF", bold: true, szHalfPt: 24, font: "宋体" },
            { text: "”", color: "0000FF", szHalfPt: 24, font: "宋体" },
            { text: "《话・卷三　末世基督座谈纪要・顺服神》", color: "0000FF", szHalfPt: 21, font: "宋体" },
            { text: "。读完神的话我心里亮堂了，愿意顺服下来尽好本分。", szHalfPt: 24, font: "宋体" },
          ],
        },
        col1: {
          runs: [
            { text: "Opening testimony. God says: ", szHalfPt: 24 },
            { text: "“", color: "0000FF", szHalfPt: 24 },
            { text: "Should people resist the environments God arranges? ", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: "(No, people should face them positively and submit.) ", color: "0000FF", bold: false, szHalfPt: 24 },
            { text: "Only this is someone with reason.", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: "” ", color: "0000FF", szHalfPt: 24 },
            { text: "(The Word, Vol. 3. The Discourses of Christ of the Last Days. Submitting to God)", color: "0000FF", szHalfPt: 21 },
            { text: ". After reading God’s words, my heart brightened and I was willing to submit.", szHalfPt: 24 },
          ],
        },
        col2: {
          runs: [
            { text: "Panimulang patotoo. Sabi ng Diyos: ", szHalfPt: 24 },
            { text: "“", color: "0000FF", szHalfPt: 24 },
            { text: "Dapat bang labanan ng tao ang lumang salin? ", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: `${longResp} `, color: "0000FF", bold: false, szHalfPt: 24 },
            { text: "Ito lamang ang taong may katwiran.", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: "” ", color: "0000FF", szHalfPt: 24 },
            { text: "(Ang Salita, Bol. 3. Pagpapasakop sa Diyos)", color: "0000FF", szHalfPt: 21 },
            { text: ". Matapos basahin ang mga salita ng Diyos, naliwanagan ang puso ko at handa na akong magpasakop.", szHalfPt: 24 },
          ],
        },
      },
    ]);
    const oldTriDoc = await parseRichDocx(updatedDocxBytes);

    const tlCatalog: LanguageCatalog = {
      langName: "菲律宾语",
      rule: tlRule,
      godSaysText: "Sabi ng Makapangyarihang Diyos:",
      commonFixedTerms: new Map([["神说：", "Sabi ng Diyos:"]]),
      citations: [],
      articles: [
        {
          zhTitle: "顺服神",
          enTitle: "Submitting to God",
          targetTitle: "Pagpapasakop sa Diyos",
          docUrl: "mock://tl-sub",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・顺服神》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・顺服神》",
          targetCite: "—Ang Salita, Bol. 3. Ang mga Diskurso ni Cristo ng mga Huling Araw. Pagpapasakop sa Diyos",
          targetBracketCite: "(Ang Salita, Bol. 3. Ang mga Diskurso ni Cristo ng mga Huling Araw. Pagpapasakop sa Diyos)",
        },
      ],
      articleDocsCache: new Map([
        [
          "mock://tl-sub",
          [
            {
              chinese: "神摆布的环境人该反抗吗？（不该，人应该积极面对顺服下来。）这才是有理智的人。",
              english: "Should people resist the environments God arranges? (No, people should face them positively and submit.) Only this is someone with reason.",
              target: `Dapat bang tutulan ng mga tao ang mga sitwasyong isinasaayos ng Diyos? ${longResp} Ito lamang ang isang taong may katwiran.`,
            },
          ],
        ],
      ]),
      bibleEntries: [],
      idioms: [],
      hymns: [],
      lordsPrayer: [],
      rosterEntries: [],
    };

    const res = runTrilingualUpdate({
      mode: "scripture_only",
      columnScope: "zh_en_target",
      langName: "菲律宾语",
      rule: tlRule,
      oldTrilingualDocx: oldTriDoc,
      catalog: tlCatalog,
    });

    const outTgt = res.rows[1].targetAfter;
    // 1. Updated God's words replaced "lumang salin" -> "mga sitwasyong isinasaayos ng Diyos"
    expect(outTgt).toContain("mga sitwasyong isinasaayos ng Diyos");
    // 2. 71-char parenthetical response stays INSIDE the quote BEFORE the citation!
    expect(outTgt.indexOf(longResp)).toBeGreaterThan(0);
    expect(outTgt.indexOf(longResp)).toBeLessThan(outTgt.indexOf("(Ang Salita, Bol. 3."));
    // 3. Trailing human testimony after the citation is 100% preserved!
    expect(outTgt).toContain("Matapos basahin ang mga salita ng Diyos, naliwanagan ang puso ko");

    // 4. Native Word Track Changes diff manuscript (_对比稿.docx) contains <w:del> and <w:ins>!
    const diffBytes = await exportWorkflowTrackChangesDiffDocx(res);
    const diffXml = new TextDecoder().decode((await unzipEntries(diffBytes)).get("word/document.xml")!);
    expect(diffXml).toContain("<w:del ");
    expect(diffXml).toContain("<w:delText");
    expect(diffXml).toContain("<w:ins ");
  });

  it("extracts complete original sentences in Tab 4 with red-strikethrough truncation comments in both column3 and comment_only modes", async () => {
    const loRule = resolvePunctuationRule("老挝语");
    // Row 0: title; Row 1: truncated quote (head cropped); Row 2: non-truncated quote introduced by "全能神的话：" (no speaker prefix)
    const rawDocBytes = await makeSimpleDocxFromRows([
      ["《专访测试》", "Feature Interview Test", ""],
      [
        "【嘉宾】全能神说：“认识自己必须得根据神的话，只有神的话才是真理。”《话・卷六　关于追求真理・什么是追求真理（一）》",
        'Guest: Almighty God says: “Self-knowledge must be based on God’s words. Only God’s words are the truth” (The Word, Vol. 6. On the Pursuit of Truth. What It Means to Pursue the Truth (I)).',
        "",
      ],
      [
        "【嘉宾】我想再读一段全能神的话：“人一生都在追求金钱与名利。”《话・卷二　关于认识神・独一无二的神自己　三》",
        "Guest: I’d like to read another passage of Almighty God’s words: “Man spends his life pursuing money and fame” (The Word, Vol. 2. On Knowing God. God Himself, the Unique III).",
        "",
      ],
    ]);
    const baseDocx = await parseRichDocx(rawDocBytes);

    const loCatalog: LanguageCatalog = {
      langName: "老挝语",
      rule: loRule,
      godSaysText: "ພຣະເຈົ້າອົງຊົງລິດທານຸພາບສູງສຸດຊົງກ່າວວ່າ:",
      commonFixedTerms: new Map(),
      citations: [],
      articles: [
        {
          zhTitle: "什么是追求真理（一）",
          enTitle: "What It Means to Pursue the Truth (I)",
          targetTitle: "ການສະແຫວງຫາຄວາມຈິງໝາຍຄວາມວ່າແນວໃດ (I)",
          docUrl: "mock://lo-v6",
          zhSubtitleCite: "——《话・卷六　关于追求真理・什么是追求真理（一）》",
          zhBracketCite: "《话・卷六　关于追求真理・什么是追求真理（一）》",
          targetCite: "—ພຣະທຳ, ເຫຼັ້ມທີ 6. ກ່ຽວກັບການສະແຫວງຫາຄວາມຈິງ. ການສະແຫວງຫາຄວາມຈິງໝາຍຄວາມວ່າແນວໃດ (I)",
          targetBracketCite: "(ພຣະທຳ, ເຫຼັ້ມທີ 6. ກ່ຽວກັບການສະແຫວງຫາຄວາມຈິງ. ການສະແຫວງຫາຄວາມຈິງໝາຍຄວາມວ່າແນວໃດ (I))",
        },
        {
          zhTitle: "独一无二的神自己　三",
          enTitle: "God Himself, the Unique III",
          targetTitle: "ພຣະເຈົ້າເອງ, ທີ່ເປັນເອກະລັກ III",
          docUrl: "mock://lo-v2",
          zhSubtitleCite: "——《话・卷二　关于认识神・独一无二的神自己　三》",
          zhBracketCite: "《话・卷二　关于认识神・独一无二的神自己　三》",
          targetCite: "—ພຣະທຳ, ເຫຼັ້ມທີ 2. ກ່ຽວກັບການຮູ້ຈັກພຣະເຈົ້າ. ພຣະເຈົ້າເອງ, ທີ່ເປັນເອກະລັກ III",
          targetBracketCite: "(ພຣະທຳ, ເຫຼັ້ມທີ 2. ກ່ຽວກັບການຮູ້ຈັກພຣະເຈົ້າ. ພຣະເຈົ້າເອງ, ທີ່ເປັນເອກະລັກ III)",
        },
      ],
      articleDocsCache: new Map([
        [
          "mock://lo-v6",
          [
            {
              chinese: "所以，认识自己必须得根据神的话，只有神的话才是真理。",
              english: "Therefore, self-knowledge must be based on God’s words. Only God’s words are the truth.",
              target: "ດັ່ງນັ້ນ, ການຮູ້ຈັກຕົນເອງຕ້ອງອີງໃສ່ພຣະທຳຂອງພຣະເຈົ້າ. ມີພຽງພຣະທຳຂອງພຣະເຈົ້າເທົ່ານັ້ນທີ່ເປັນຄວາມຈິງ.",
            },
          ],
        ],
        [
          "mock://lo-v2",
          [
            {
              chinese: "前面一句完整话。人一生都在追求金钱与名利。",
              english: "A preceding complete sentence. Man spends his life pursuing money and fame.",
              target: "ປະໂຫຍກກ່ອນໜ້າທີ່ສົມບູນ. ຄົນໃຊ້ທັງຊີວິດຕາມຫາເງິນ ແລະ ຊື່ສຽງ.",
            },
          ],
        ],
      ]),
      bibleEntries: [],
      idioms: [],
      hymns: [],
      lordsPrayer: [],
      rosterEntries: [],
    };

    // Option 1: column3
    const resCol3 = runExtractScriptureDoc({
      mode: "fellowship_doc",
      placementMode: "column3",
      langName: "老挝语",
      rule: loRule,
      baseDocx,
      catalog: loCatalog,
    });
    // Row 1: Complete sentence (retaining "ດັ່ງນັ້ນ, " head!), speaker prefix present, period before citation stripped, trailing period after citation!
    expect(resCol3.rows[1].targetAfter).toBe(
      "ພຣະເຈົ້າອົງຊົງລິດທານຸພາບສູງສຸດຊົງກ່າວວ່າ: “ດັ່ງນັ້ນ, ການຮູ້ຈັກຕົນເອງຕ້ອງອີງໃສ່ພຣະທຳຂອງພຣະເຈົ້າ. ມີພຽງພຣະທຳຂອງພຣະເຈົ້າເທົ່ານັ້ນທີ່ເປັນຄວາມຈິງ” (ພຣະທຳ, ເຫຼັ້ມທີ 6. ກ່ຽວກັບການສະແຫວງຫາຄວາມຈິງ. ການສະແຫວງຫາຄວາມຈິງໝາຍຄວາມວ່າແນວໃດ (I)).",
    );
    expect(resCol3.rows[1].comment).toContain("【需截取】");
    expect(resCol3.rows[1].commentRuns?.some((r) => r.strike && r.color === "FF0000")).toBe(true);

    // Row 2: Introduced by "全能神的话：" -> NO speaker prefix, sliced cleanly to second complete sentence, and comment explicitly says 无需截取!
    expect(resCol3.rows[2].targetAfter).toBe(
      "“ຄົນໃຊ້ທັງຊີວິດຕາມຫາເງິນ ແລະ ຊື່ສຽງ” (ພຣະທຳ, ເຫຼັ້ມທີ 2. ກ່ຽວກັບການຮູ້ຈັກພຣະເຈົ້າ. ພຣະເຈົ້າເອງ, ທີ່ເປັນເອກະລັກ III).",
    );
    expect(resCol3.rows[2].comment).toContain("无需截取");

    const col3Bytes = await exportWorkflowResultToDocx(resCol3);
    const col3CommentsXml = new TextDecoder().decode((await unzipEntries(col3Bytes)).get("word/comments.xml")!);
    expect(col3CommentsXml).toContain("<w:strike/>");
    expect(col3CommentsXml).toContain('w:val="FF0000"');
    expect(col3CommentsXml).toContain("【无需截取】完整原句");

    // Option 2: comment_only (Col 3 left empty, full blue+bold quote + truncation note written into Word comment!)
    const resCommentOnly = runExtractScriptureDoc({
      mode: "fellowship_doc",
      placementMode: "comment_only",
      langName: "老挝语",
      rule: loRule,
      baseDocx,
      catalog: loCatalog,
    });
    expect(resCommentOnly.rows[1].targetAfter).toBe("");
    expect(resCommentOnly.rows[2].targetAfter).toBe("");
    const commentOnlyBytes = await exportWorkflowResultToDocx(resCommentOnly);
    const parsedCommentOnly = await parseRichDocx(commentOnlyBytes);
    expect(parsedCommentOnly.rows[1].cells[2]?.text ?? "").toBe("");
    const coCommentsXml = new TextDecoder().decode((await unzipEntries(commentOnlyBytes)).get("word/comments.xml")!);
    expect(coCommentsXml).toContain("ພຣະເຈົ້າອົງຊົງລິດທານຸພາບສູງສຸດຊົງກ່າວວ່າ:");
    expect(coCommentsXml).toContain("<w:b/>");
    expect(coCommentsXml).toContain("<w:strike/>");
  });

  it("formats Polish YTB excerpts with space after speaker prefix, complete original sentence, and Vol 4 shortened part citations", () => {
    const plRule = resolvePunctuationRule("波兰语");
    const plCat: LanguageCatalog = {
      langName: "波兰语",
      rule: plRule,
      godSaysText: "Bóg Wszechmogący mówi:",
      commonFixedTerms: new Map(),
      citations: [],
      articles: [
        {
          zhTitle: "第八条　让人只顺服他，而不是顺服真理、顺服神（三）",
          enTitle: "Item Eight: They Would Have People Submit Only to Them (Part Three)",
          targetTitle: "Punkt ósmy (Cz. 3)",
          docUrl: "mock://pl-v4-8-3",
          zhSubtitleCite: "——《话・卷四　揭示敌基督・第八条　让人只顺服他，而不是顺服真理、顺服神（三）》",
          zhBracketCite: "《话・卷四　揭示敌基督・第八条　让人只顺服他，而不是顺服真理、顺服神（三）》",
          targetCite: "Punkt ósmy: Chcą, by ludzie podporządkowywali się tylko im… (Cz. 3), w: Słowo, t. 4, Demaskowanie antychrystów",
          targetBracketCite: "(Punkt ósmy: Chcą, by ludzie podporządkowywali się tylko im… (Cz. 3), w: Słowo, t. 4, Demaskowanie antychrystów)",
        },
      ],
      articleDocsCache: new Map([
        [
          "mock://pl-v4-8-3",
          [
            {
              chinese: "所以，真理是一切正面事物的实际。",
              english: "Therefore, the truth is the reality of all positive things.",
              target: "Dlatego też prawda jest rzeczywistością wszystkich rzeczy pozytywnych.",
            },
          ],
        ],
      ]),
      bibleEntries: [],
      idioms: [],
      hymns: [],
      lordsPrayer: [],
      rosterEntries: [],
    };

    const grid = [
      ["序号", "日期", "中文", "英文最终版", "备注", "提取", "摘自", "g", "外文摘自", "链接", "波兰语"],
      [
        "1",
        "",
        "全能神说：“真理是一切正面事物的实际。” ——《话・卷四 揭示敌基督・第八条（三）》",
        'Almighty God says: "The truth is the reality of all positive things." (The Word, Vol. 4. Exposing Antichrists. Item Eight (Part Three))',
        "",
        "",
        "",
        "",
        "",
        "",
        "",
      ],
    ];

    const res = runExtractScriptureYtb({
      mode: "ytb_excerpts",
      langName: "波兰语",
      rule: plRule,
      grid,
      catalog: plCat,
    });
    expect(res.rows[0].targetAfter).toBe(
      "Bóg Wszechmogący mówi: „Dlatego też prawda jest rzeczywistością wszystkich rzeczy pozytywnych”.\nPunkt ósmy: Chcą, by ludzie podporządkowywali się tylko im… (Cz. 3), w: Słowo, t. 4, Demaskowanie antychrystów",
    );
  });

  it("prevents duplicate Armenian speaker prefixes and double Armenian periods ))։։ in script-to-article", async () => {
    const hyRule = resolvePunctuationRule("亚美尼亚");
    const tplBytes = await makeSimpleDocxFromRows([
      ["47　我认识到自己太自私", "47. I Realized How Selfish I Was"],
      [
        "后来我看到全能神的话说：“受造之物应该顺服造物主。”《话・卷一　神的显现与作工・第五篇》我心里很受感动。",
        "Later I read Almighty God’s words: “Created beings should submit to the Creator” (The Word, Vol. 1. The Appearance and Work of God. Chapter 5). I was deeply moved.",
      ],
    ]);
    // Style the quote blue+bold in Col 0/Col 1 so extractStyledSegmentsFromRow classifies mixed_god_words
    const rawTpl = await parseRichDocx(tplBytes);
    const richTplBytes = await buildUpdatedDocx(rawTpl, [
      {
        rowIndex: 1,
        col0: {
          runs: [
            { text: "后来我看到全能神的话说：", szHalfPt: 24, font: "宋体" },
            { text: "“", color: "0000FF", szHalfPt: 24, font: "宋体" },
            { text: "受造之物应该顺服造物主。", color: "0000FF", bold: true, szHalfPt: 24, font: "宋体" },
            { text: "”", color: "0000FF", szHalfPt: 24, font: "宋体" },
            { text: "《话・卷一　神的显现与作工・第五篇》", color: "0000FF", szHalfPt: 21, font: "宋体" },
            { text: "我心里很受感动。", szHalfPt: 24, font: "宋体" },
          ],
        },
        col1: {
          runs: [
            { text: "Later I read Almighty God’s words: ", szHalfPt: 24 },
            { text: "“", color: "0000FF", szHalfPt: 24 },
            { text: "Created beings should submit to the Creator", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: "” ", color: "0000FF", szHalfPt: 24 },
            { text: "(The Word, Vol. 1. The Appearance and Work of God. Chapter 5)", color: "0000FF", szHalfPt: 21 },
            { text: ". I was deeply moved.", szHalfPt: 24 },
          ],
        },
      },
    ]);
    const richTpl = await parseRichDocx(richTplBytes);
    const scriptDoc = gridToScriptDocument("hy.xlsx", [
      ["Line", "Character", "Chinese", "English", "Armenian"],
      ["1", "Title", "我认识到自己太自私", "I Realized How Selfish I Was", "Ես հասկացա, թե որքան եսասեր էի"],
      ["2", "VO", "后来我看到全能神的话说：", "Later I read Almighty God’s words:", "Ավելի ուշ կարդացի Ամենակարող Աստծո խոսքերը."],
      [
        "3",
        "VO",
        "全能神说：“受造之物应该顺服造物主。”",
        "Almighty God says: “Created beings should submit to the Creator.”",
        "Ամենակարող Աստված ասում է. «Արարածները պետք է հնազանդվեն Արարչին»։",
      ],
      ["4", "VO", "我心里很受感动。", "I was deeply moved.", "Սիրտս շատ հուզվեց։"],
    ]);

    const hyCat: LanguageCatalog = {
      langName: "亚美尼亚",
      rule: hyRule,
      godSaysText: "Ամենակարող Աստված ասում է.",
      commonFixedTerms: new Map(),
      citations: [],
      articles: [
        {
          zhTitle: "第五篇",
          enTitle: "Chapter 5",
          targetTitle: "Գլուխ 5",
          docUrl: "",
          zhSubtitleCite: "——《话・卷一　神的显现与作工・第五篇》",
          zhBracketCite: "《话・卷一　神的显现与作工・第五篇》",
          targetCite: "—Խոսքը, հ. 1. Գլուխ 5",
          targetBracketCite: "(Խոսքը, հ. 1. Գլուխ 5)։",
        },
      ],
      articleDocsCache: new Map(),
      bibleEntries: [],
      idioms: [],
      hymns: [],
      lordsPrayer: [],
      rosterEntries: [],
    };

    const res = runScriptToArticle({
      langName: "亚美尼亚",
      rule: hyRule,
      templateDocx: richTpl,
      scriptDoc,
      catalog: hyCat,
    });
    const r1 = res.rows[1].targetAfter;
    expect(r1).not.toContain("Ամենակարող Աստված ասում է. «Ամենակարող Աստված ասում է.");
    expect(r1).not.toContain("։։");
    expect(r1).toContain("(Խոսքը, հ. 1. Գլուխ 5)։");
  });

  it.runIf(HAS_EN_HTML_DIR)(
    "indexes the real 4 GB18030 Word HTML compilation files in 《话在肉身显现》最新稿 and updates 2-col 中英 manuscripts cleanly",
    async () => {
      const files = fs
        .readdirSync(EN_HTML_DIR)
        .filter((f) => /\.(?:html|htm)$/i.test(f))
        .sort();
      expect(files.length).toBeGreaterThanOrEqual(4);

      const allArticles = files.flatMap((fn) => {
        const bytes = new Uint8Array(fs.readFileSync(path.join(EN_HTML_DIR, fn)));
        return parseWordHtmlCompilation(decodeWordHtmlBytes(bytes), fn);
      });
      expect(allArticles.length).toBeGreaterThan(500);

      const enCat = buildEnglishCatalogFromHtmlData({
        folderPath: EN_HTML_DIR,
        fileNames: files,
        articles: allArticles,
      });

      for (const probe of [
        "《话・卷一　神的显现与作工・基督起初的发表・第五篇》",
        "《话・卷二　关于认识神・独一无二的神自己　三》",
        "《话・卷六　关于追求真理・怎样追求真理（五）》",
        "《话・卷七　关于追求真理・怎样追求真理（二十）》",
      ]) {
        const hit = findArticleInCatalog(enCat.articles, probe, probe);
        expect(hit, `Expected HTML catalog hit for ${probe}`).not.toBeNull();
        expect(enCat.articleDocsCache.get(hit!.docUrl)?.length ?? 0).toBeGreaterThan(0);
      }
      // Verify no (s) or (pl) remains anywhere in the indexed English HTML corpus
      for (const paras of enCat.articleDocsCache.values()) {
        for (const p of paras) {
          expect(p.target).not.toMatch(/\b(?:you|your|yours|yourself|yourselves)\((?:s|pl)\)/i);
        }
      }
    },
    25000,
  );

  it.runIf(HAS_DEC23_SAMPLES)(
    "verifies real Dec 23 ground-truth fixes across Korean #01 (no Bible clobber & book angle brackets), Vietnamese #39 (no cursor lag), and Spanish/Thai #45 reports",
    async () => {
      // 1. Korean #01: Default updateBible=false keeps Catholic inline Bible quotes ('...'(마태 24:30), '...'(묵시 1:7)) untouched!
      const koOld = await parseRichDocx(
        new Uint8Array(fs.readFileSync(path.join(DEC23_DIR, "旧稿--中英韩_1一名天主教神父的归回路.docx"))),
      );
      const koBase = await parseRichDocx(
        new Uint8Array(fs.readFileSync(path.join(DEC23_DIR, "中英X_台前三_01_一名天主教神父的归回路_20250922.docx"))),
      );
      const koRule = resolvePunctuationRule("韩语");
      const koMockCat: LanguageCatalog = {
        langName: "韩语",
        rule: koRule,
        godSaysText: "전능하신 하나님께서 말씀하셨습니다.",
        commonFixedTerms: new Map(),
        citations: [],
        articles: [],
        articleDocsCache: new Map(),
        bibleEntries: [
          {
            chapterRef: "Revelation 1:7",
            chinese: "看哪，他驾云降临",
            english: "Behold, He comes with clouds",
            targetText: "볼지어다 그가 구름을 타고 오시리라",
          },
        ],
        idioms: [],
        hymns: [],
        lordsPrayer: [],
        rosterEntries: [],
      };
      const koRes = runTrilingualUpdate({
        mode: "scripture_only",
        updateBible: false,
        langName: "韩语",
        rule: koRule,
        oldTrilingualDocx: koOld,
        zhEnBaseDocx: koBase,
        catalog: koMockCat,
      });
      const allKoOut = koRes.rows.map((r) => r.targetAfter).join("\n");
      expect(allKoOut).toContain("(마태 24:30)");
      expect(allKoOut).toContain("(묵시 1:7)");
      expect(allKoOut).not.toContain("(계 1:7) '(묵시 1:7)");
      expect(allKoOut).not.toContain("≪ “");

      // 2. Vietnamese #39: Mode B dialogue_and_scripture aligns rows 6..8 without lagging behind Row 5's translated God's words!
      const viOld = await parseRichDocx(
        new Uint8Array(fs.readFileSync(path.join(DEC23_DIR, "旧中英越_台前九_39_为何我不能坦然接受本分_20260416.docx"))),
      );
      const viBase = await parseRichDocx(
        new Uint8Array(fs.readFileSync(path.join(DEC23_DIR, "中英X_台前九_39_为何我不能坦然接受本分_20260726.docx"))),
      );
      const viFin = await parseRichDocx(
        new Uint8Array(fs.readFileSync(path.join(DEC23_DIR, "中英越_台前九_39_为何我不能坦然接受本分_20260416.docx"))),
      );
      const viSheets = await readXlsxAllSheets(
        new Uint8Array(
          fs.readFileSync(path.join(DEC23_DIR, "28-越语-014《为何我不能坦然接受本分》20260305 的副本.xlsx")),
        ),
      );
      const viScriptSheet = viSheets.find((s) => /书稿分行稿|分行稿|定稿/i.test(s.name)) ?? viSheets[0];
      const viScriptDoc = gridToScriptDocument("vi39.xlsx", viScriptSheet.rows);
      const viRes = runTrilingualUpdate({
        mode: "dialogue_and_scripture",
        langName: "越南语",
        rule: resolvePunctuationRule("越南语"),
        oldTrilingualDocx: viOld,
        zhEnBaseDocx: viBase,
        newScriptDoc: viScriptDoc,
      });
      // Row 6 (index 5) opening must match Row 6 of human ground-truth, NOT Row 5's post-quote narration!
      expect(viRes.rows[5].targetAfter.slice(0, 28)).toBe(viFin.rows[5].cells[2].text.slice(0, 28));

      // 3. Spanish & Thai #45 Report-to-Article: curly quotes, skipped Chinese-only outline rows, speaker names, Thai headings & Angsana New 16pt!
      const repBase = await parseRichDocx(
        new Uint8Array(
          fs.readFileSync(path.join(DEC23_DIR, "中英X_45_2027年《赞美之声》元旦综艺汇演特别报道（上）_20261220.docx")),
        ),
      );
      const esCsv = readCsvGrid(
        fs.readFileSync(
          path.join(
            DEC23_DIR,
            "24-美西语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261219 - Script-fy+sh+td-20261220.csv",
          ),
          "utf8",
        ),
      );
      const esRes = runReportToArticle({
        reportKind: "church_life",
        langName: "西语",
        rule: resolvePunctuationRule("西语"),
        hostGender: "female",
        zhEnDocx: repBase,
        scriptDoc: gridToScriptDocument("es45.csv", esCsv),
      });
      const allEsText = esRes.rows.map((r) => r.targetAfter).join("\n");
      expect(allEsText).toContain("Cocup:");
      expect(allEsText).toContain("“");
      expect(allEsText).not.toContain('". de La Palabra');
      // Internal Chinese-only outline rows (where English col is empty) are skipped cleanly
      for (const r of esRes.rows) {
        if (r.chinese.trim() && !r.english.trim()) {
          expect(r.status).toBe("skipped");
          expect(r.targetAfter).toBe("");
        }
      }

      const thCsv = readCsvGrid(
        fs.readFileSync(
          path.join(
            DEC23_DIR,
            "29-泰语-45《2027年《赞美之声》元旦综艺汇演特别报道（上）》20261220 - 其它语种用.csv",
          ),
          "utf8",
        ),
      );
      const thRes = runReportToArticle({
        reportKind: "church_life",
        langName: "泰语",
        rule: resolvePunctuationRule("泰语"),
        hostGender: "female",
        zhEnDocx: repBase,
        scriptDoc: gridToScriptDocument("th45.csv", thCsv),
      });
      const allThText = thRes.rows.map((r) => r.targetAfter).join("\n");
      expect(allThText).toContain("บทนำ");
      expect(allThText).toContain("คำกล่าวปิดท้าย");
      expect(allThText).not.toContain("@");
      const thOutDocx = await exportWorkflowResultToDocx(thRes);
      const thDocXml = new TextDecoder().decode((await unzipEntries(thOutDocx)).get("word/document.xml")!);
      expect(thDocXml).toContain("Angsana New");
      expect(thDocXml).toContain('w:sz w:val="32"');
    },
    25000,
  );
});
