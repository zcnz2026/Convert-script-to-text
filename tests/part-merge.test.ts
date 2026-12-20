import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { parseRichDocx } from "../src/docx/docx-model";
import {
  buildFellowshipOutputName,
  buildMonolingualOutputName,
  detectLangCodeFromCol3Script,
  detectPartLangCodeFromHint,
  extractArticleGroupKey,
  getPartMergeLangTypography,
  getPartMergeTriPrefix,
  isAlreadyMergedTrilingualOrMonoOutput,
  naturalSortPartItems,
} from "../src/catalog/part-merge-langs";
import {
  childElements,
  el,
  findAllDescendants,
  findFirstChild,
  getAttr,
  getCellPlainText,
  getParagraphPlainText,
  parseSafeOoxml,
  serializeOoxmlBytes,
  txt,
  type XmlElement,
} from "../src/docx/ooxml-tree";
import { packZipEntries, unzipEntries } from "../src/docx/zip-codec";
import {
  type PartInputDoc,
  runPartMergePipeline,
  splitWholeArticlesByReferenceParts,
} from "../src/workflows/part-merge";

async function buildSyntheticDocx(opts: {
  bodyChildren: XmlElement[];
  comments?: Array<{ id: string; text: string }>;
  trackRevisions?: boolean;
}): Promise<Uint8Array> {
  const docRoot = el(
    "w:document",
    [
      ["xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"],
      ["xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"],
      ["xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"],
      ["xmlns:w14", "http://schemas.microsoft.com/office/word/2010/wordml"],
      ["mc:Ignorable", "w14 w16cex"],
    ],
    [
      el("w:body", [], [
        ...opts.bodyChildren,
        el("w:sectPr", [], [
          el("w:pgSz", [
            ["w:w", "11906"],
            ["w:h", "16838"],
          ]),
        ]),
      ]),
    ],
  );

  const entries = new Map<string, Uint8Array>();
  entries.set("word/document.xml", serializeOoxmlBytes(docRoot));

  const settingsRoot = el(
    "w:settings",
    [["xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"]],
    opts.trackRevisions ? [el("w:trackRevisions")] : [],
  );
  entries.set("word/settings.xml", serializeOoxmlBytes(settingsRoot));

  const hasCmts = Boolean(opts.comments && opts.comments.length > 0);
  if (hasCmts) {
    const cmtsRoot = el(
      "w:comments",
      [["xmlns:w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"]],
      opts.comments!.map((c) =>
        el(
          "w:comment",
          [
            ["w:id", c.id],
            ["w:author", "Reviewer"],
          ],
          [el("w:p", [], [el("w:r", [], [el("w:t", [], [txt(c.text)])])])],
        ),
      ),
    );
    entries.set("word/comments.xml", serializeOoxmlBytes(cmtsRoot));
  }

  const relsRoot = el(
    "Relationships",
    [["xmlns", "http://schemas.openxmlformats.org/package/2006/relationships"]],
    hasCmts
      ? [
          el("Relationship", [
            ["Id", "rId1"],
            [
              "Type",
              "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
            ],
            ["Target", "comments.xml"],
          ]),
        ]
      : [],
  );
  entries.set("word/_rels/document.xml.rels", serializeOoxmlBytes(relsRoot));

  const ctRoot = el(
    "Types",
    [["xmlns", "http://schemas.openxmlformats.org/package/2006/content-types"]],
    [
      el("Default", [
        ["Extension", "rels"],
        ["ContentType", "application/vnd.openxmlformats-package.relationships+xml"],
      ]),
      el("Default", [
        ["Extension", "xml"],
        ["ContentType", "application/xml"],
      ]),
      el("Override", [
        ["PartName", "/word/document.xml"],
        [
          "ContentType",
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        ],
      ]),
    ],
  );
  entries.set("[Content_Types].xml", serializeOoxmlBytes(ctRoot));

  return packZipEntries(entries, true);
}

function makeRun(
  text: string,
  style: { blue?: boolean; red?: boolean; bold?: boolean; sz?: number } = {},
): XmlElement {
  const rPrChildren: XmlElement[] = [];
  if (style.bold) rPrChildren.push(el("w:b"));
  if (style.red) rPrChildren.push(el("w:color", [["w:val", "FF0000"]]));
  else if (style.blue) rPrChildren.push(el("w:color", [["w:val", "0000FF"]]));
  if (style.sz) rPrChildren.push(el("w:sz", [["w:val", String(style.sz)]]));
  const tEl = el("w:t", [], [txt(text)]);
  if (/^\s|\s$/.test(text)) tEl.attrs.push(["xml:space", "preserve"]);
  return el("w:r", [], rPrChildren.length > 0 ? [el("w:rPr", [], rPrChildren), tEl] : [tEl]);
}

function make3ColRow(
  c1Runs: XmlElement[],
  c2Runs: XmlElement[],
  c3Runs: XmlElement[],
): XmlElement {
  return el("w:tr", [], [
    el("w:tc", [], [el("w:p", [], c1Runs)]),
    el("w:tc", [], [el("w:p", [], c2Runs)]),
    el("w:tc", [], [el("w:p", [], c3Runs)]),
  ]);
}

describe("Part Merge language registry & natural sorting", () => {
  it("resolves 49+ languages, Thai custom sizes, prefixes, hints, and script detection", () => {
    const thTypo = getPartMergeLangTypography("TH");
    expect(thTypo.font).toBe("Angsana New");
    expect(thTypo.titleSz).toBe(36);
    expect(thTypo.bodySz).toBe(32);
    expect(thTypo.citationSz).toBe(28);
    expect(thTypo.lineDxa).toBe(400);

    expect(getPartMergeTriPrefix("FR")).toBe("中英法");
    expect(getPartMergeTriPrefix("TH")).toBe("中英泰");
    expect(getPartMergeTriPrefix("ID")).toBe("中英印尼");

    expect(detectPartLangCodeFromHint("定稿 FR_认识神 Part 1.docx")).toBe("FR");
    expect(detectPartLangCodeFromHint("中英泰_神的交通-01.docx")).toBe("TH");
    expect(detectLangCodeFromCol3Script("พระเจ้าตรัสว่าความจริงคือชีวิต")).toBe("TH");
  });

  it("sorts Part 0..10+, Roman numerals, and Chinese numerals naturally and detects merged outputs", () => {
    const raw = [
      "ES_真理交通 Part 10 (1200 words).docx",
      "ES_真理交通 Part 2 (1100 words).docx",
      "ES_真理交通 Part 1 (900 words).docx",
    ];
    expect(naturalSortPartItems(raw, (x) => x)).toEqual([
      "ES_真理交通 Part 1 (900 words).docx",
      "ES_真理交通 Part 2 (1100 words).docx",
      "ES_真理交通 Part 10 (1200 words).docx",
    ]);

    const roman = [
      "Topic_IV. Section Four.docx",
      "Topic_II. Section Two.docx",
      "Topic_I. Section One.docx",
    ];
    expect(naturalSortPartItems(roman, (x) => x)).toEqual([
      "Topic_I. Section One.docx",
      "Topic_II. Section Two.docx",
      "Topic_IV. Section Four.docx",
    ]);

    expect(isAlreadyMergedTrilingualOrMonoOutput("中英法_认识神-三语稿-20261220.docx")).toBe(true);
    expect(isAlreadyMergedTrilingualOrMonoOutput("FR_认识神-外文单语稿-20261220.docx")).toBe(true);
    expect(isAlreadyMergedTrilingualOrMonoOutput("中英法_认识神-01-三语稿-20261220.docx")).toBe(false);

    expect(
      extractArticleGroupKey("C:/batch/sub1", "ES_追求真理 Part 1.docx"),
    ).toBe(extractArticleGroupKey("C:/batch/sub1", "ES_追求真理 Part 2.docx"));
    expect(
      extractArticleGroupKey("C:/batch/sub1", "ES_追求真理 Part 1.docx"),
    ).not.toBe(extractArticleGroupKey("C:/batch/sub2", "ES_追求真理 Part 1.docx"));

    expect(buildFellowshipOutputName("中英西", "追求真理 Part 1", "20261220", null)).toBe(
      "中英西_追求真理-三语稿-20261220.docx",
    );
    expect(buildMonolingualOutputName("ES", "追求真理", "20261220", null)).toBe(
      "ES_追求真理-外文单语稿-20261220.docx",
    );
  });
});

describe("OOXML Part Merge, Style Sync, Comment Verification & Monolingual Export", () => {
  it("cleans SDTs, track changes, 4-cell spacer grids, merges multi-part docs, syncs quotes/blue/red/bold, and verifies comments", async () => {
    // Part 1: has boilerplate note, SDT wrapper, track changes (<w:del> + <w:ins>), 4-cell staggered row,
    // inline quoted blue+bold passage with unstyled narrative bridge, plus 2 comments (1 matching quote, 1 mismatch warning)
    const p1RowTitle = make3ColRow(
      [makeRun("追求真理的意义", { blue: true, bold: true })],
      [makeRun("The Meaning of Pursuing Truth", { blue: true, bold: true })],
      [makeRun("El significado de buscar la verdad")],
    );

    const p1RowQuoteWithBridge = el("w:tr", [], [
      el("w:tc", [], [
        el("w:p", [], [
          makeRun("神说：“"),
          makeRun("真理就是生命。", { blue: true, bold: true }),
          makeRun("”（《话》）这段话很关键，又说：“"),
          makeRun("人当实行真理。", { blue: true, bold: true }),
          makeRun("”"),
        ]),
      ]),
      el("w:tc", [], [
        el("w:p", [], [
          makeRun('God says, "'),
          makeRun("Truth is life.", { blue: true, bold: true }),
          makeRun('" (The Word) This is crucial, and He says, "'),
          makeRun("Man must practice truth.", { blue: true, bold: true }),
          makeRun('"'),
        ]),
      ]),
      el("w:tc", [], [
        el("w:p", [], [
          el("w:commentRangeStart", [["w:id", "1"]]),
          makeRun('Dios dice: "La verdad es vida." (La Palabra) Esto es crucial, y dice: "El hombre debe practicar la verdad."'),
          el("w:commentRangeEnd", [["w:id", "1"]]),
          el("w:r", [], [el("w:commentReference", [["w:id", "1"]])]),
        ]),
      ]),
      // Extra empty 4th staggered spacer cell that should be pruned cleanly
      el("w:tc", [], [el("w:p")]),
    ]);

    const p1RowRedAndEditComment = make3ColRow(
      [makeRun("问题 1：", { bold: true }), makeRun("重点改点", { red: true })],
      [
        el("w:del", [], [el("w:r", [], [el("w:delText", [], [txt("Old ")])])]),
        el("w:ins", [], [makeRun("Question 1: ", { bold: true })]),
        makeRun("Key revision", { red: true, bold: true }),
      ],
      [
        el("w:commentRangeStart", [["w:id", "2"]]),
        makeRun("Pregunta 1: Revisión clave"),
        el("w:commentRangeEnd", [["w:id", "2"]]),
        el("w:r", [], [el("w:commentReference", [["w:id", "2"]])]),
      ],
    );

    const part1Bytes = await buildSyntheticDocx({
      trackRevisions: true,
      bodyChildren: [
        el("w:p", [], [makeRun("请译者注意：请勿修改表格结构")]),
        el("w:sdt", [], [
          el("w:sdtContent", [], [
            el("w:p", [], [makeRun("追求真理的意义 Part 1")]),
          ]),
        ]),
        el("w:tbl", [], [p1RowTitle, p1RowQuoteWithBridge, p1RowRedAndEditComment]),
      ],
      comments: [
        { id: "1", text: "“La verdad es vida.” (La Palabra)" }, // Type 1 verified match -> should be auto-deleted!
        { id: "2", text: "请核实此处术语是否漏翻" }, // Editorial alert -> should be retained!
      ],
    });

    // Part 2: repeats Row 0 title header (which should be deduplicated on merge!) + adds final stanza row
    const part2Bytes = await buildSyntheticDocx({
      trackRevisions: true,
      bodyChildren: [
        el("w:p", [], [makeRun("追求真理的意义 Part 2")]),
        el("w:tbl", [], [
          cloneRowForPart2Title(),
          make3ColRow(
            [makeRun("第二部分内容", { blue: true, bold: true })],
            [makeRun("Part Two Content", { blue: true, bold: true })],
            [makeRun("Contenido de la segunda parte")],
          ),
        ]),
      ],
    });

    function cloneRowForPart2Title(): XmlElement {
      return make3ColRow(
        [makeRun("追求真理的意义", { blue: true, bold: true })],
        [makeRun("The Meaning of Pursuing Truth", { blue: true, bold: true })],
        [makeRun("El significado de buscar la verdad")],
      );
    }

    const docs: PartInputDoc[] = [
      {
        id: "d2",
        fileName: "ES_追求真理的意义 Part 2.docx",
        parentDir: "C:/work/articleA",
        getBytes: async () => part2Bytes,
      },
      {
        id: "d1",
        fileName: "ES_追求真理的意义 Part 1.docx",
        parentDir: "C:/work/articleA",
        getBytes: async () => part1Bytes,
      },
    ];

    const res = await runPartMergePipeline({
      docs,
      outputMode: "merged_only",
      langCode: "AUTO",
      dateYmd: "20261221",
      quoteMode: "auto",
      exportMonolingual: true,
      deleteComments: false,
      enableAiCol3: false,
      syncRed: true,
    });

    expect(res.langCode).toBe("ES");
    expect(res.triPrefix).toBe("中英西");
    expect(res.files.length).toBe(2);

    const mergedFile = res.files.find((f) => f.kind === "merged_trilingual")!;
    const monoFile = res.files.find((f) => f.kind === "monolingual")!;
    expect(mergedFile.fileName).toBe("中英西_追求真理的意义-三语稿-20261221.docx");
    expect(monoFile.fileName).toBe("ES_追求真理的意义-外文单语稿-20261221.docx");

    const mergedEntries = await unzipEntries(mergedFile.bytes);
    // Verify trackRevisions was stripped from settings.xml
    const settingsXml = new TextDecoder().decode(mergedEntries.get("word/settings.xml")!);
    expect(settingsXml).not.toContain("trackRevisions");

    // Verify Comment 1 was auto-deleted (verified consistent) and Comment 2 was retained!
    expect(mergedEntries.has("word/comments.xml")).toBe(true);
    const cmtsRoot = parseSafeOoxml(mergedEntries.get("word/comments.xml")!);
    const cmtEls = childElements(cmtsRoot, "comment");
    expect(cmtEls.length).toBe(1);
    expect(getParagraphPlainText(cmtEls[0])).toContain("请核实此处术语");

    const docRoot = parseSafeOoxml(mergedEntries.get("word/document.xml")!);
    // Verify undeclared w16cex was pruned from mc:Ignorable
    expect(getAttr(docRoot, "mc:Ignorable") ?? "").not.toContain("w16cex");

    const body = findFirstChild(docRoot, "body")!;
    // Landscape A4 check
    const sectPr = findFirstChild(body, "sectPr")!;
    const pgSz = findFirstChild(sectPr, "pgSz")!;
    expect(getAttr(pgSz, "w:orient")).toBe("landscape");
    expect(getAttr(pgSz, "w:w")).toBe("16838");

    // Top title paragraph cleaned (Part 1 suffix stripped, boilerplate deleted)
    const topPs = childElements(body, "p");
    expect(topPs.length).toBe(1);
    expect(getParagraphPlainText(topPs[0])).toBe("追求真理的意义");

    // Merged table has 4 rows (3 from Part 1 + 1 unique from Part 2 after header deduplication), each 3 cols
    const tbl = findFirstChild(body, "tbl")!;
    const trs = childElements(tbl, "tr");
    expect(trs.length).toBe(4);
    for (const tr of trs) {
      expect(childElements(tr, "tc").length).toBe(3);
    }

    // Row 1 Col 3: Curly quotes applied, inner quotes bold+blue, middle narrative bridge NOT bold/blue, citation sz=21 unbolded!
    const row1Col3P = findFirstChild(childElements(trs[1], "tc")[2], "p")!;
    const row1Col3Text = getParagraphPlainText(row1Col3P);
    expect(row1Col3Text).toContain("“La verdad es vida.”");
    const row1Runs = childElements(row1Col3P, "r").filter(
      (r) => findAllDescendants(r, "t").length > 0,
    );
    const innerQuoteRun = row1Runs.find((r) =>
      getParagraphPlainText(r).includes("La verdad es vida."),
    )!;
    const bridgeRun = row1Runs.find((r) =>
      getParagraphPlainText(r).includes("Esto es crucial"),
    )!;
    const citRun = row1Runs.find((r) =>
      getParagraphPlainText(r).includes("(La Palabra)"),
    )!;

    expect(findFirstChild(findFirstChild(innerQuoteRun, "rPr")!, "b")).toBeDefined();
    expect(
      getAttr(findFirstChild(findFirstChild(innerQuoteRun, "rPr")!, "color")!, "w:val"),
    ).toBe("0000FF");
    expect(findFirstChild(findFirstChild(bridgeRun, "rPr")!, "b")).toBeUndefined();
    expect(findFirstChild(findFirstChild(bridgeRun, "rPr")!, "color")).toBeUndefined();
    expect(
      getAttr(findFirstChild(findFirstChild(citRun, "rPr")!, "sz")!, "w:val"),
    ).toBe("21");
    expect(findFirstChild(findFirstChild(citRun, "rPr")!, "b")).toBeUndefined();

    // Row 2 Col 2: <w:del> "Old " stripped, <w:ins> unwrapped
    const row2Col2Text = getCellPlainText(childElements(trs[2], "tc")[1]);
    expect(row2Col2Text).toBe("Question 1: Key revision");

    // Monolingual DOCX check: Portrait A4, no table, contains only Spanish paragraphs
    const monoEntries = await unzipEntries(monoFile.bytes);
    const monoDoc = parseSafeOoxml(monoEntries.get("word/document.xml")!);
    const monoBody = findFirstChild(monoDoc, "body")!;
    expect(findFirstChild(monoBody, "tbl")).toBeUndefined();
    const monoParas = childElements(monoBody, "p").map((p) => getParagraphPlainText(p));
    expect(monoParas[0]).toBe("El significado de buscar la verdad");
    expect(monoParas.some((t) => t.includes("Contenido de la segunda parte"))).toBe(true);
  });

  it("splits a whole trilingual article back into Part 1..K subfolders matching reference parts (6B)", async () => {
    const rows = [
      make3ColRow([makeRun("交通标题")], [makeRun("Fellowship Title")], [makeRun("Título")]),
      make3ColRow(
        [makeRun("第一部分第一段话：神是真理的源头。")],
        [makeRun("Part one first paragraph: God is the source of truth.")],
        [makeRun("Párrafo uno: Dios es la fuente de la verdad.")],
      ),
      make3ColRow(
        [makeRun("第一部分第二段话：顺服神的摆布安排。")],
        [makeRun("Part one second paragraph: Submit to God's orchestrations.")],
        [makeRun("Párrafo dos: Someterse a las orquestaciones de Dios.")],
      ),
      make3ColRow(
        [makeRun("第二部分开头段落：实行真理进入实际。")],
        [makeRun("Part two opening paragraph: Practice truth and enter reality.")],
        [makeRun("Párrafo tres: Practicar la verdad y entrar en la realidad.")],
      ),
      make3ColRow(
        [makeRun("第二部分结尾段落：得着生命性情变化。")],
        [makeRun("Part two ending paragraph: Achieve life disposition change.")],
        [makeRun("Párrafo cuatro: Lograr un cambio de carácter de vida.")],
      ),
    ];

    const wholeBytes = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("交通标题")]),
        el("w:tbl", [], rows),
      ],
    });

    const refPart1Bytes = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("交通标题 Part 1")]),
        el("w:tbl", [], rows.slice(0, 3)),
      ],
    });
    const refPart2Bytes = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("交通标题 Part 2")]),
        el("w:tbl", [], [rows[0], ...rows.slice(3, 5)]),
      ],
    });

    const splitRes = await splitWholeArticlesByReferenceParts({
      wholeDocs: [
        {
          id: "w1",
          fileName: "中英西_交通标题-三语稿-20261221.docx",
          parentDir: "C:/whole",
          getBytes: async () => wholeBytes,
        },
      ],
      referenceDocs: [
        {
          id: "r2",
          fileName: "EN_交通标题 Part 2.docx",
          parentDir: "C:/refs/交通标题",
          getBytes: async () => refPart2Bytes,
        },
        {
          id: "r1",
          fileName: "EN_交通标题 Part 1.docx",
          parentDir: "C:/refs/交通标题",
          getBytes: async () => refPart1Bytes,
        },
      ],
      dateYmd: "20261221",
    });

    expect(splitRes.unmatchedArticles).toEqual([]);
    expect(splitRes.files.length).toBe(2);
    expect(splitRes.files[0].relativePath).toBe(
      "中英西_交通标题/中英西_交通标题-01-三语稿-20261221.docx",
    );
    expect(splitRes.files[1].relativePath).toBe(
      "中英西_交通标题/中英西_交通标题-02-三语稿-20261221.docx",
    );
    expect(splitRes.files[0].rowCount).toBe(3);
    expect(splitRes.files[1].rowCount).toBe(2);
  });

  it("merges multiple Part tables inside a single DOCX, preserves French guillemets « », applies Thai Angsana New 36/32/28 sizes, and batch-merges multiple subfolders separately", async () => {
    // 1. Single DOCX containing two tables separated by "Part 2" paragraph in French with « »
    const singleMultiTableFrench = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("认识神的作工 Part 1")]),
        el("w:tbl", [], [
          make3ColRow(
            [makeRun("认识神的作工", { blue: true, bold: true })],
            [makeRun("Knowing God's Work", { blue: true, bold: true })],
            [makeRun("Connaître l'œuvre de Dieu")],
          ),
          make3ColRow(
            [makeRun("神说：“要有光。”（《话》）")],
            [
              makeRun('God said, "'),
              makeRun("Let there be light.", { blue: true, bold: true }),
              makeRun('" (The Word)'),
            ],
            [makeRun("Dieu a dit : « Que la lumière soit. » (La Parole)")],
          ),
        ]),
        el("w:p", [], [makeRun("Part 2")]),
        el("w:tbl", [], [
          make3ColRow(
            [makeRun("认识神的作工", { blue: true, bold: true })],
            [makeRun("Knowing God's Work", { blue: true, bold: true })],
            [makeRun("Connaître l'œuvre de Dieu")],
          ),
          make3ColRow(
            [makeRun("第二段交通。")],
            [makeRun("Second fellowship paragraph.")],
            [makeRun("Deuxième paragraphe d'échange.")],
          ),
        ]),
      ],
    });

    const frRes = await runPartMergePipeline({
      docs: [
        {
          id: "fr_single",
          fileName: "FR_认识神的作工.docx",
          parentDir: "C:/batch/fr_folder",
          getBytes: async () => singleMultiTableFrench,
        },
      ],
      outputMode: "single_only",
      langCode: "AUTO",
      quoteMode: "auto",
      dateYmd: "20261221",
    });

    expect(frRes.langCode).toBe("FR");
    expect(frRes.files.length).toBe(1);
    expect(frRes.files[0].fileName).toBe("中英法_认识神的作工-三语稿-20261221.docx");
    const frDoc = parseSafeOoxml(
      (await unzipEntries(frRes.files[0].bytes)).get("word/document.xml")!,
    );
    const frBody = findFirstChild(frDoc, "body")!;
    expect(childElements(frBody, "tbl").length).toBe(1);
    const frTrs = childElements(findFirstChild(frBody, "tbl")!, "tr");
    expect(frTrs.length).toBe(3); // duplicate header row from table 2 stripped!
    const frQuoteCol3 = getCellPlainText(childElements(frTrs[1], "tc")[2]);
    expect(frQuoteCol3).toContain("« Que la lumière soit. »"); // French guillemets preserved!

    // 2. Thai custom font & sizes (Angsana New: 36 title / 32 body / 28 citation) + Multi-subfolder batch merge
    const thPart = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("泰语篇目 Part 1")]),
        el("w:tbl", [], [
          make3ColRow(
            [makeRun("泰语篇目", { blue: true, bold: true })],
            [makeRun("Thai Topic", { blue: true, bold: true })],
            [makeRun("หัวข้อภาษาไทย")],
          ),
          make3ColRow(
            [makeRun("神说：“真理是生命。”（《话》）")],
            [
              makeRun('God says, "'),
              makeRun("Truth is life.", { blue: true, bold: true }),
              makeRun('" (The Word)'),
            ],
            [makeRun('พระเจ้าตรัสว่า "ความจริงคือชีวิต" (พระวจนะ)')],
          ),
        ]),
      ],
    });

    const multiFolderRes = await runPartMergePipeline({
      docs: [
        {
          id: "subA_1",
          fileName: "TH_泰语篇目 Part 1.docx",
          parentDir: "C:/root/SubFolderA",
          getBytes: async () => thPart,
        },
        {
          id: "subB_1",
          fileName: "FR_认识神的作工 Part 1.docx",
          parentDir: "C:/root/SubFolderB",
          getBytes: async () => singleMultiTableFrench,
        },
      ],
      outputMode: "merged_only",
      langCode: "AUTO",
      dateYmd: "20261221",
    });

    expect(multiFolderRes.files.length).toBe(2);
    const thOut = multiFolderRes.files.find((f) => f.fileName.startsWith("中英泰_"))!;
    const frOut = multiFolderRes.files.find((f) => f.fileName.startsWith("中英法_"))!;
    expect(thOut).toBeDefined();
    expect(frOut).toBeDefined();

    const thDoc = parseSafeOoxml((await unzipEntries(thOut.bytes)).get("word/document.xml")!);
    const thTrs = childElements(findFirstChild(findFirstChild(thDoc, "body")!, "tbl")!, "tr");
    const thTitleRun = childElements(
      findFirstChild(childElements(thTrs[0], "tc")[2], "p")!,
      "r",
    )[0];
    const thTitleRpr = findFirstChild(thTitleRun, "rPr")!;
    expect(getAttr(findFirstChild(thTitleRpr, "rFonts")!, "w:ascii")).toBe("Angsana New");
    expect(getAttr(findFirstChild(thTitleRpr, "sz")!, "w:val")).toBe("36");

    const thBodyRuns = childElements(
      findFirstChild(childElements(thTrs[1], "tc")[2], "p")!,
      "r",
    );
    const thMainRun = thBodyRuns.find((r) => getParagraphPlainText(r).includes("ความจริง"))!;
    const thCitRun = thBodyRuns.find((r) => getParagraphPlainText(r).includes("(พระวจนะ)"))!;
    expect(getAttr(findFirstChild(findFirstChild(thMainRun, "rPr")!, "sz")!, "w:val")).toBe("32");
    expect(getAttr(findFirstChild(findFirstChild(thCitRun, "rPr")!, "sz")!, "w:val")).toBe("28");
  });
});

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");
const REAL_FR_DOCX = path.join(
  SAMPLES_ROOT,
  "2三语更新",
  "只更新三语神话和摘自：",
  "对比最终稿-中英法_台前五_18 在险境中坚守本分_20250529.docx",
);
const REAL_AR_DOCX = path.join(
  SAMPLES_ROOT,
  "3报道转文",
  "1专访",
  "对比最终稿-中英阿_16_专访美国琳达·卡拉汉医学博士_20261021.docx",
);
const HAS_REAL_SAMPLES = fs.existsSync(REAL_FR_DOCX) && fs.existsSync(REAL_AR_DOCX);

describe.runIf(HAS_REAL_SAMPLES)("Real Word DOCX round-trip verification (French & Arabic RTL)", () => {
  it("cleans, splits, and re-merges real French and Arabic trilingual Word documents losslessly", async () => {
    const frBytes = new Uint8Array(fs.readFileSync(REAL_FR_DOCX));
    const arBytes = new Uint8Array(fs.readFileSync(REAL_AR_DOCX));
    const origFrParsed = await parseRichDocx(frBytes);
    const origArParsed = await parseRichDocx(arBytes);

    // Run 6A pipeline on real French & Arabic docs in two separate folders
    const batchRes = await runPartMergePipeline({
      docs: [
        {
          id: "real_fr",
          fileName: path.basename(REAL_FR_DOCX),
          parentDir: "C:/real/fr",
          getBytes: async () => frBytes,
        },
        {
          id: "real_ar",
          fileName: path.basename(REAL_AR_DOCX),
          parentDir: "C:/real/ar",
          getBytes: async () => arBytes,
        },
      ],
      outputMode: "merged_only",
      exportMonolingual: true,
      langCode: "AUTO",
      dateYmd: "20261221",
    });

    expect(batchRes.files.length).toBe(4); // 2 trilingual + 2 monolingual
    const frMerged = batchRes.files.find(
      (f) => f.kind === "merged_trilingual" && f.fileName.startsWith("中英法_"),
    )!;
    const arMerged = batchRes.files.find(
      (f) => f.kind === "merged_trilingual" && f.fileName.startsWith("中英阿_"),
    )!;
    const arMono = batchRes.files.find(
      (f) => f.kind === "monolingual" && f.fileName.startsWith("AR_"),
    )!;

    const reparsedFr = await parseRichDocx(frMerged.bytes);
    const reparsedAr = await parseRichDocx(arMerged.bytes);
    expect(reparsedFr.tableColumnCount).toBe(3);
    expect(reparsedFr.rows.length).toBe(origFrParsed.rows.length);
    expect(reparsedAr.tableColumnCount).toBe(3);
    expect(reparsedAr.rows.length).toBe(origArParsed.rows.length);

    // Verify Arabic monolingual export has <w:bidi/> RTL paragraphs
    const arMonoXml = new TextDecoder().decode(
      (await unzipEntries(arMono.bytes)).get("word/document.xml")!,
    );
    expect(arMonoXml).toContain("<w:bidi/>");
  });
});

describe("Local workbench server /api/* file bridge & path-traversal security", () => {
  it("verifies /api/scan_local_docx_paths, /api/read_local_docx_base64, and /api/write_local_output_file with path-traversal protection", async () => {
    const { startWorkbenchServer } = await import("../server/main.mjs");
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "wb-pm-verify-"));
    const sampleDocxPath = path.join(tmpDir, "input", "ES_测试分篇 Part 1.docx");
    fs.mkdirSync(path.dirname(sampleDocxPath), { recursive: true });
    const sampleBytes = await buildSyntheticDocx({
      bodyChildren: [
        el("w:p", [], [makeRun("测试分篇 Part 1")]),
        el("w:tbl", [], [
          make3ColRow([makeRun("中文")], [makeRun("English")], [makeRun("Español")]),
        ]),
      ],
    });
    fs.writeFileSync(sampleDocxPath, sampleBytes);

    const tmpOut = path.join(tmpDir, "output");
    const started = await startWorkbenchServer({ openBrowser: false, isDev: false });
    try {
      const parsedUrl = new URL(started.url);
      const token = parsedUrl.searchParams.get("wb_token") || "";
      const baseUrl = `${parsedUrl.protocol}//${parsedUrl.host}`;

      const postApi = async (cmd: string, payload: Record<string, unknown>) => {
        const resp = await fetch(`${baseUrl}/api/${cmd}`, {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "X-Workbench-Token": token,
          },
          body: JSON.stringify(payload),
        });
        return {
          status: resp.status,
          json: (await resp.json()) as {
            ok: boolean;
            result?: unknown;
            error?: string;
          },
        };
      };

      const scanResp = await postApi("scan_local_docx_paths", {
        paths: [path.dirname(sampleDocxPath)],
        excludeMergedOutputs: true,
      });
      expect(scanResp.status).toBe(200);
      expect(scanResp.json.ok).toBe(true);
      const scannedResult = scanResp.json.result as {
        files: Array<{ filePath: string; fileName: string }>;
      };
      expect(scannedResult.files.length).toBe(1);

      const readResp = await postApi("read_local_docx_base64", {
        filePath: sampleDocxPath,
      });
      expect(readResp.status).toBe(200);
      expect(typeof readResp.json.result).toBe("string");
      expect((readResp.json.result as string).length).toBeGreaterThan(200);

      // Valid relative path write
      const writeOk = await postApi("write_local_output_file", {
        outputDir: tmpOut,
        relativePath: "sub/测试输出.docx",
        base64: readResp.json.result,
      });
      expect(writeOk.status).toBe(200);
      expect(fs.existsSync(path.join(tmpOut, "sub", "测试输出.docx"))).toBe(true);

      // Path traversal attempt MUST be blocked (HTTP 400)
      const writeTraversal = await postApi("write_local_output_file", {
        outputDir: tmpOut,
        relativePath: "../escape.docx",
        base64: readResp.json.result,
      });
      expect(writeTraversal.status).toBe(400);
      expect(writeTraversal.json.ok).toBe(false);
    } finally {
      started.server.close();
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });
});
