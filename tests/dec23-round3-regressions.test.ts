import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import {
  detectLangCodeFromCol3Script,
  detectPartLangCodeFromHint,
} from "../src/catalog/part-merge-langs";
import {
  childElements,
  findAllDescendants,
  findFirstChild,
  getAttr,
  getElementDirectText,
  parseSafeOoxml,
} from "../src/docx/ooxml-tree";
import { readXlsxRichSheets } from "../src/docx/script-table-reader";
import { packZipEntries, unzipEntries } from "../src/docx/zip-codec";
import { parseBatchManifestRows } from "../src/workflows/batch-manifest";
import { buildPairedBatchJobs, type RawBatchCandidateFile } from "../src/workflows/batch-pairing";
import { previewExpectedOutputNames, runPartMergePipeline } from "../src/workflows/part-merge";

const JAKARTA_32_PATH =
  "C:/Users/newnew/Downloads/中英X_32_印度尼西亚・雅加达全能神教会的经历见证：真理使人释放自由_20260917 1.docx";
const HAS_JAKARTA_32 = fs.existsSync(JAKARTA_32_PATH);

function formatParagraphRunsSummary(p: ReturnType<typeof parseSafeOoxml>): string {
  return childElements(p, "r")
    .map((r) => {
      const rPr = findFirstChild(r, "rPr");
      const c = rPr && findFirstChild(rPr, "color") ? getAttr(findFirstChild(rPr, "color")!, "w:val") : "";
      const bEl = rPr ? findFirstChild(rPr, "b") : undefined;
      const b =
        bEl && (getAttr(bEl, "w:val") ?? "true") !== "0" && (getAttr(bEl, "w:val") ?? "true") !== "false"
          ? "B"
          : "";
      const sz = rPr && findFirstChild(rPr, "sz") ? getAttr(findFirstChild(rPr, "sz")!, "w:val") : "";
      const text = findAllDescendants(r, "t")
        .map((t) => getElementDirectText(t))
        .join("");
      return `[${[c, b, sz].filter(Boolean).join(":")}]${text}`;
    })
    .join("");
}

describe("2026-12-24 Round 3 Regressions: Batch Manifest, Multi-Language Shared Base & Col 3 Format Sync", () => {
  it("parses standard 3-column (A=标题, B=剧本链接, C=底稿链接) and multi-column Smart Chip config tables", () => {
    // 1. Standard 3-column A/B/C sheet
    const stdRows = [
      [{ text: "标题" }, { text: "剧本表格链接" }, { text: "底稿文档链接" }],
      [
        { text: "我摆脱了名利的捆绑" },
        { text: "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789/edit#gid=0" },
        { text: "https://docs.google.com/document/d/1ZxYwVuTsRqPoNmLkJiHgFeDcBa9876543210/edit" },
      ],
      [
        { text: "24-美西语-089《不敢反映问题的背后》" },
        { text: "https://docs.google.com/spreadsheets/u/0/d/1SheetId089AbCdEfGhIjKlMnOpQrStUvWxYz/edit" },
        { text: "https://docs.google.com/document/u/1/d/1DriveDocxId089ZxYwVuTsRqPoNmLkJiHgFe/edit" },
      ],
    ];
    const parsedStd = parseBatchManifestRows(stdRows, "越南语");
    expect(parsedStd).toHaveLength(2);
    expect(parsedStd[0].title).toBe("我摆脱了名利的捆绑");
    expect(parsedStd[0].langName).toBe("越南语");
    expect(parsedStd[0].onlineScriptUrl).toContain("spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789");
    expect(parsedStd[0].onlineBaseDocxUrl).toContain("document/d/1ZxYwVuTsRqPoNmLkJiHgFeDcBa9876543210");
    expect(parsedStd[1].langName).toBe("西语");
    expect(parsedStd[1].onlineBaseDocxUrl).toContain("1DriveDocxId089ZxYwVuTsRqPoNmLkJiHgFe");

    // 2. Multi-column sheet with BOTH 台前文章中文底稿 (Google Smart Chip) AND 中英底稿链接 + 剧本表格 Smart Chip
    const smartChipRows = [
      [
        { text: "中文标题" },
        { text: "台前文章中文底稿" },
        { text: "中英底稿链接" },
        { text: "外文剧本表格" },
      ],
      [
        { text: "得福欲望破灭后" },
        {
          text: "台前九090",
          url: "https://docs.google.com/document/d/1ChineseOnlyDraftDocIdShouldNotBePicked999/edit",
        },
        {
          text: "https://docs.google.com/document/d/1CorrectZhEnBilingualBaseDocId090AbCdEfGh/edit",
        },
        {
          text: "18-泰语-090《得福欲望破灭后》",
          url: "https://docs.google.com/spreadsheets/d/1ThaiScriptSheetId090AbCdEfGhIjKlMnOpQrSt/edit",
        },
      ],
    ];
    const parsedChips = parseBatchManifestRows(smartChipRows, "越南语");
    expect(parsedChips).toHaveLength(1);
    expect(parsedChips[0].title).toBe("得福欲望破灭后");
    expect(parsedChips[0].langName).toBe("泰语");
    expect(parsedChips[0].onlineBaseDocxUrl).toBe(
      "https://docs.google.com/document/d/1CorrectZhEnBilingualBaseDocId090AbCdEfGh/edit",
    );
    expect(parsedChips[0].onlineScriptUrl).toBe(
      "https://docs.google.com/spreadsheets/d/1ThaiScriptSheetId090AbCdEfGhIjKlMnOpQrSt/edit",
    );
  });

  it("extracts worksheet cell hyperlinks and HYPERLINK() formulas in readXlsxRichSheets", async () => {
    const enc = new TextEncoder();
    const xlsxBytes = await packZipEntries(
      new Map<string, Uint8Array>([
        [
          "xl/workbook.xml",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="配置表" sheetId="1" r:id="rId1"/></sheets></workbook>`,
          ),
        ],
        [
          "xl/_rels/workbook.xml.rels",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>`,
          ),
        ],
        [
          "xl/worksheets/sheet1.xml",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData>` +
              `<row r="1"><c r="A1" t="inlineStr"><is><t>中文标题</t></is></c><c r="B1" t="inlineStr"><is><t>剧本表格链接</t></is></c><c r="C1" t="inlineStr"><is><t>中英底稿链接</t></is></c></row>` +
              `<row r="2"><c r="A2" t="inlineStr"><is><t>走出金钱名利的漩涡</t></is></c><c r="B2" t="inlineStr"><is><t>28-越语-096剧本</t></is></c><c r="C2" t="str"><f>HYPERLINK("https://docs.google.com/document/d/1BaseDoc096AbCdEfGhIjKlMnOpQrStUvWx/edit","中英X_096")</f><v>中英X_096</v></c></row>` +
              `</sheetData><hyperlinks><hyperlink ref="B2" r:id="rIdLink1"/></hyperlinks></worksheet>`,
          ),
        ],
        [
          "xl/worksheets/_rels/sheet1.xml.rels",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><Relationships><Relationship Id="rIdLink1" Target="https://docs.google.com/spreadsheets/d/1ScriptSheet096AbCdEfGhIjKlMnOpQrSt/edit" TargetMode="External"/></Relationships>`,
          ),
        ],
      ]),
    );

    const tabs = await readXlsxRichSheets(xlsxBytes);
    expect(tabs).toHaveLength(1);
    const drafts = parseBatchManifestRows(tabs[0].rows, "西语");
    expect(drafts).toHaveLength(1);
    expect(drafts[0].title).toBe("走出金钱名利的漩涡");
    expect(drafts[0].langName).toBe("越南语");
    expect(drafts[0].onlineScriptUrl).toContain("1ScriptSheet096AbCdEfGhIjKlMnOpQrSt");
    expect(drafts[0].onlineBaseDocxUrl).toContain("1BaseDoc096AbCdEfGhIjKlMnOpQrStUvWx");
  });

  it("pairs 1 shared report base .docx across multiple different-language scripts for multi-threaded conversion", () => {
    const sharedBase: RawBatchCandidateFile = {
      id: "base_1",
      fileName: "中英X_45_2027年元旦特别报道_20261220.docx",
      parentDir: "C:/reports",
      ext: ".docx",
    };
    const scripts: RawBatchCandidateFile[] = [
      { id: "s1", fileName: "24-美西语-45报道剧本.csv", parentDir: "C:/reports", ext: ".csv" },
      { id: "s2", fileName: "18-泰语-45报道剧本.csv", parentDir: "C:/reports", ext: ".csv" },
      { id: "s3", fileName: "15-荷语-45报道剧本.xlsx", parentDir: "C:/reports", ext: ".xlsx" },
      { id: "s4", fileName: "12-腊语-45报道剧本.xlsx", parentDir: "C:/reports", ext: ".xlsx" },
    ];

    const drafts = buildPairedBatchJobs(scripts, {
      workflowId: "report-to-article",
      sharedBaseDocx: sharedBase,
    });

    expect(drafts).toHaveLength(4);
    expect(drafts.map((d) => d.detectedLangName)).toEqual(["西语", "泰语", "荷兰语", "希腊语"]);
    for (const d of drafts) {
      expect(d.baseDocxFile?.fileName).toBe("中英X_45_2027年元旦特别报道_20261220.docx");
      expect(d.scriptFile).toBeDefined();
    }
  });

  it("falls back cleanly to fallbackDir when write_local_output_file encounters non-existent drive like A:\\", async () => {
    const { startWorkbenchServer } = await import("../server/main.mjs");
    const started = await startWorkbenchServer({ isDev: false, openBrowser: false });
    const parsedUrl = new URL(started.url);
    const token = parsedUrl.searchParams.get("wb_token") || "";
    const tmpFallback = fs.mkdtempSync(path.join(os.tmpdir(), "wb-drive-fallback-"));

    try {
      const resp = await fetch(`http://127.0.0.1:${started.port}/api/write_local_output_file`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "X-Workbench-Token": token,
        },
        body: JSON.stringify({
          outputDir: "A:\\",
          fallbackDir: tmpFallback,
          relativePath: "中英苗_真理使人释放自由-三语稿.docx",
          base64: Buffer.from("PK-test-docx").toString("base64"),
        }),
      });
      const json = (await resp.json()) as {
        ok: boolean;
        result?: { savedPath: string; usedFallbackDir?: string };
        error?: string;
      };
      expect(json.ok).toBe(true);
      expect(json.result?.usedFallbackDir).toBe(path.resolve(tmpFallback));
      expect(fs.existsSync(json.result!.savedPath)).toBe(true);
    } finally {
      started.server.close();
      fs.rmSync(tmpFallback, { recursive: true, force: true });
    }
  });

  it("does not false-match country names inside 中英X_ story titles and detects Hmong Col 3 script", () => {
    expect(
      detectPartLangCodeFromHint(
        "中英X_32_印度尼西亚・雅加达全能神教会的经历见证：真理使人释放自由_20260917 1.docx",
      ),
    ).toBe("");
    expect(
      detectPartLangCodeFromHint("中英X_33_意大利全能神教会的经历见证_20260918.docx"),
    ).toBe("");
    const hmongSample =
      "Pawg Ntseeg Vajtswv Tus Uas Muaj Hwj Chim Loj Kawg Nkaus Hauv Nroog Yakaatas, Cov Kwv Tij Thiab Cov Nkauj Muam";
    expect(detectLangCodeFromCol3Script(hmongSample)).toBe("HMN");

    const previewMap = previewExpectedOutputNames({
      docs: [
        {
          id: "d1",
          fileName: "中英X_32_印度尼西亚・雅加达全能神教会的经历见证：真理使人释放自由_20260917.docx",
          parentDir: "C:/Downloads",
          baseTitle: "印度尼西亚・雅加达全能神教会的经历见证：真理使人释放自由",
          partNum: null,
          col3Sample: hmongSample,
        },
      ],
      outputMode: "merged_only",
      langCode: "AUTO",
      dateYmd: "20261224",
    });
    expect(previewMap.get("d1")).toBe(
      "中英苗_印度尼西亚・雅加达全能神教会的经历见证：真理使人释放自由-三语稿-20261224.docx",
    );
  });

  it("ignores OOXML <w:pPr><w:rPr><w:b/></w:rPr> pilcrow formatting and mirrors Col 2 alignment, indent, and font sizes onto Col 3", async () => {
    const enc = new TextEncoder();
    const docXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:tbl><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
      // Row 1: Centered 14pt (sz=28) long Hmong title (> 180 chars)
      `<w:tr>` +
      `<w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="0000FF"/><w:sz w:val="28"/></w:rPr><w:t>经历见证标题</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="0000FF"/><w:sz w:val="28"/></w:rPr><w:t>Experiential Testimonies From The Church of Almighty God: The Truth Sets People Free</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:pPr><w:jc w:val="both"/><w:ind w:left="141" w:right="141"/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Pawg Ntseeg Vajtswv Tus Uas Muaj Hwj Chim Loj Kawg Nkaus Hauv Nroog Yakaatas, Teb Chaws Initonixias Cov Lus Tim Khawv Uas Hais Txog Txoj Kev Ntsib Kev Pom: Qhov Tseeb Ua Rau Tib Neeg Dim</w:t></w:r></w:p></w:tc>` +
      `</w:tr>` +
      // Row 2: Speaker prefix + red parenthetical + pilcrow <w:pPr><w:rPr><w:b/></w:rPr> trap!
      `<w:tr>` +
      `<w:tc><w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr><w:r><w:t>【莉莉】我想分享一下。（好！）感谢神！</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:pPr><w:ind w:firstLine="482"/><w:rPr><w:b/></w:rPr></w:pPr>` +
      `<w:r><w:rPr><w:b/><w:color w:val="0000FF"/><w:sz w:val="24"/></w:rPr><w:t>Lili:</w:t></w:r>` +
      `<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve"> Hello, brothers and sisters!</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="EE0000"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve"> (Hello!)</w:t></w:r>` +
      `<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve"> Thank God!</w:t></w:r>` +
      `</w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>【Lilis】 Nyob zoo, cov kwv tij thiab cov nkauj muam! (Nyob zoo!) Ua tsaug rau Vajtswv!</w:t></w:r></w:p></w:tc>` +
      `</w:tr>` +
      // Row 3: Narrative + Blue non-bold "Almighty God says: “" + Blue bold quote + nested-paren citation
      `<w:tr>` +
      `<w:tc><w:p><w:r><w:t>我看到一段神的话。全能神说：“人把名和利看得很重。”（《话・卷六・关于追求真理・怎样追求真理（十二）》）</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:pPr><w:ind w:firstLine="480"/><w:rPr><w:b/></w:rPr></w:pPr>` +
      `<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>I read a passage of God’s words.</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve"> Almighty God says: “</w:t></w:r>` +
      `<w:r><w:rPr><w:b/><w:color w:val="0000FF"/><w:sz w:val="24"/></w:rPr><w:t>Man places great importance on fame and gain.</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">” </w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/><w:sz w:val="21"/></w:rPr><w:t>(The Word, Vol. 6. On the Pursuit of the Truth. How to Pursue the Truth (12))</w:t></w:r>` +
      `</w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Kuv tau nyeem ib nqe lus ntawm Vajtswv cov lus. Vajtswv Tus Uas Muaj Hwj Chim Loj Kawg Nkaus hais tias: "Tib neeg saib lub koob npe thiab kev tau txais txiaj ntsig tseem ceeb heev." (Txoj Lus, Ntim 6. Hais Txog Kev Caum Qhov Tseeb. Yuav Caum Qhov Tseeb Li Cas (12))</w:t></w:r></w:p></w:tc>` +
      `</w:tr>` +
      `</w:tbl></w:body></w:document>`;

    const docxBytes = await packZipEntries(
      new Map<string, Uint8Array>([
        [
          "[Content_Types].xml",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
          ),
        ],
        [
          "_rels/.rels",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
          ),
        ],
        [
          "word/_rels/document.xml.rels",
          enc.encode(
            `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
          ),
        ],
        ["word/document.xml", enc.encode(docXml)],
      ]),
    );

    const res = await runPartMergePipeline({
      docs: [
        {
          id: "syn_1",
          fileName: "中英X_32_印度尼西亚・雅加达教会见证.docx",
          parentDir: "C:/test",
          getBytes: async () => docxBytes,
        },
      ],
      outputMode: "merged_only",
      langCode: "AUTO",
      exportMonolingual: false,
      enableAiCol3: false,
      syncRed: true,
    });

    expect(res.langCode).toBe("HMN");
    expect(res.triPrefix).toBe("中英苗");

    const outEntries = await unzipEntries(res.files[0].bytes);
    const outRoot = parseSafeOoxml(outEntries.get("word/document.xml")!);
    const trs = childElements(findFirstChild(findFirstChild(outRoot, "body")!, "tbl")!, "tr");

    // Row 1 Col 3: centered, no stray indent, 14pt (sz=28), blue + bold
    const r1p3 = childElements(childElements(trs[0], "tc")[2], "p")[0];
    const r1pPr = findFirstChild(r1p3, "pPr")!;
    expect(getAttr(findFirstChild(r1pPr, "jc")!, "w:val")).toBe("center");
    expect(findFirstChild(r1pPr, "ind")).toBeUndefined();
    expect(formatParagraphRunsSummary(r1p3)).toContain("[0000FF:B:28]Pawg Ntseeg Vajtswv");

    // Row 2 Col 3: firstLine=482 mirrored, 【Lilis】 blue+bold, body NOT bolded, (Nyob zoo!) red!
    const r2p3 = childElements(childElements(trs[1], "tc")[2], "p")[0];
    const r2pPr = findFirstChild(r2p3, "pPr")!;
    expect(getAttr(findFirstChild(r2pPr, "ind")!, "w:firstLine")).toBe("482");
    const r2Summary = formatParagraphRunsSummary(r2p3);
    expect(r2Summary).toContain("[0000FF:B:24]【Lilis】");
    expect(r2Summary).toContain("[24] Nyob zoo, cov kwv tij thiab cov nkauj muam! ");
    expect(r2Summary).toContain("[FF0000:24](Nyob zoo!)");
    expect(r2Summary).toContain("[24] Ua tsaug rau Vajtswv!");

    // Row 3 Col 3: narrative plain black 24, introducer blue non-bold 24, quote body blue+bold 24, nested citation blue non-bold 21
    const r3p3 = childElements(childElements(trs[2], "tc")[2], "p")[0];
    const r3Summary = formatParagraphRunsSummary(r3p3);
    expect(r3Summary).toContain("[24]Kuv tau nyeem ib nqe lus ntawm Vajtswv cov lus.");
    expect(r3Summary).toContain("[0000FF:24]Vajtswv Tus Uas Muaj Hwj Chim Loj Kawg Nkaus hais tias: “");
    expect(r3Summary).toContain("[0000FF:B:24]Tib neeg saib lub koob npe");
    expect(r3Summary).toContain("[0000FF:21](Txoj Lus, Ntim 6.");
  });

  it.skipIf(!HAS_JAKARTA_32)(
    "processes the real 100-row Jakarta #32 Hmong .docx deterministically in < 600ms with 100% accurate Col 3 formatting",
    async () => {
      const rawBytes = new Uint8Array(fs.readFileSync(JAKARTA_32_PATH));
      const logs: string[] = [];
      const t0 = performance.now();
      const res = await runPartMergePipeline({
        docs: [
          {
            id: "jkt32",
            fileName: path.basename(JAKARTA_32_PATH),
            parentDir: path.dirname(JAKARTA_32_PATH),
            getBytes: async () => rawBytes,
          },
        ],
        outputMode: "merged_only",
        langCode: "AUTO",
        exportMonolingual: true,
        enableAiCol3: false,
        syncRed: true,
        onLog: (m) => logs.push(m),
      });
      const elapsedMs = performance.now() - t0;

      expect(elapsedMs).toBeLessThan(600);
      expect(res.langCode).toBe("HMN");
      expect(res.triPrefix).toBe("中英苗");
      expect(logs.join("\n")).toContain("AI/本地 0 段");

      const triFile = res.files.find((f) => f.kind === "merged_trilingual")!;
      const outEntries = await unzipEntries(triFile.bytes);
      const outRoot = parseSafeOoxml(outEntries.get("word/document.xml")!);
      const trs = childElements(findFirstChild(findFirstChild(outRoot, "body")!, "tbl")!, "tr");
      expect(trs).toHaveLength(100);

      // R1: centered 14pt blue+bold
      const r1p3 = childElements(childElements(trs[0], "tc")[2], "p")[0];
      expect(getAttr(findFirstChild(findFirstChild(r1p3, "pPr")!, "jc")!, "w:val")).toBe("center");
      expect(formatParagraphRunsSummary(r1p3)).toContain("[0000FF:B:28]Pawg Ntseeg Vajtswv");

      // R3 & R11: speaker prefix blue+bold, body plain black unbolded
      const r3Sum = formatParagraphRunsSummary(childElements(childElements(trs[2], "tc")[2], "p")[0]);
      expect(r3Sum).toContain("[0000FF:B:24]【Tus Tshaj Xov】");
      expect(r3Sum).toContain("[24] Nyob zoo, cov phooj ywg");

      const r11Sum = formatParagraphRunsSummary(childElements(childElements(trs[10], "tc")[2], "p")[0]);
      expect(r11Sum).toContain("[0000FF:B:24]【Cov Kwv Tij Thiab Cov Nkauj Muam】");
      expect(r11Sum).toContain("[24] Nyob zoo sawv ntxov!");

      // R15 & R33: black outer quotes around blue hymn title
      const r15Sum = formatParagraphRunsSummary(childElements(childElements(trs[14], "tc")[2], "p")[0]);
      expect(r15Sum).toContain("Hu Zaj Nkauj Ntawm Vajtswv Cov Lus: “");
      expect(r15Sum).toContain("[0000FF:B:24]Vajtswv Xav Kom Tib Neeg Caum Qhov Tseeb Thiab Ciaj Sia");
      expect(r15Sum).toContain("[24]”");

      // R28 & R60: red parentheticals synced
      const r28Sum = formatParagraphRunsSummary(childElements(childElements(trs[27], "tc")[2], "p")[0]);
      expect(r28Sum).toContain("[0000FF:B:24]【Lilis】");
      expect(r28Sum).toContain("[FF0000:24](Nyob zoo!)");

      const r60Sum = formatParagraphRunsSummary(childElements(childElements(trs[59], "tc")[2], "p")[0]);
      expect(r60Sum).toContain("[24]Kev nthuav tawm ntawm Vajtswv cov lus");
      expect(r60Sum).toContain("[FF0000:24](“Ib tug neeg tso nws lub npe tseg");

      // R47: right-aligned 10.5pt blue non-bold citation
      const r47p3 = childElements(childElements(trs[46], "tc")[2], "p")[0];
      expect(getAttr(findFirstChild(findFirstChild(r47p3, "pPr")!, "jc")!, "w:val")).toBe("right");
      expect(formatParagraphRunsSummary(r47p3)).toContain(
        "[0000FF:21]—Raws Tus Me Nyuam Yaj Qab thiab Hu Cov Nkauj Tshiab",
      );

      // R59, R61, R63: blue non-bold introducer + blue+bold God's words + 10.5pt blue citation
      for (const rIdx of [58, 60, 62]) {
        const sum = formatParagraphRunsSummary(childElements(childElements(trs[rIdx], "tc")[2], "p")[0]);
        expect(sum).toContain("[0000FF:24]Vajtswv Tus Uas Muaj Hwj Chim Loj Kawg Nkaus hais tias: “");
        expect(sum).toContain("[0000FF:B:24]");
        expect(sum).toContain("[0000FF:21](Txoj Lus,");
      }
    },
  );
});
