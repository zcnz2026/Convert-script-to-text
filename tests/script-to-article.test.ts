import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { LanguageCatalog } from "../src/catalog/catalog-types";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { isBlueColor, parseRichDocx } from "../src/docx/docx-model";
import { gridToScriptDocument, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { runScriptToArticle } from "../src/workflows/script-to-article";
import { exportWorkflowResultToDocx } from "../src/workflows/shared-helpers";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");

async function loadSample095() {
  const xlsxBytes = new Uint8Array(
    fs.readFileSync(
      path.join(SAMPLES_ROOT, "1剧转文", "28-越语-095《追求婚姻美满就能得到幸福吗》20250829.xlsx"),
    ),
  );
  const sheets = await readXlsxAllSheets(xlsxBytes);
  const scriptDoc = gridToScriptDocument(sheets[0].name, sheets[0].rows);

  const templateBytes = new Uint8Array(
    fs.readFileSync(
      path.join(
        SAMPLES_ROOT,
        "1剧转文",
        "中英X_台前九_95_追求婚姻美满就能得到幸福吗_20260424_20260312.docx",
      ),
    ),
  );
  const templateDocx = await parseRichDocx(templateBytes);
  return { scriptDoc, templateDocx };
}

const HAS_S2A_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "1剧转文"));

describe.runIf(HAS_S2A_SAMPLES)("Workflow 1: 剧转文 (script-to-article)", () => {
  it("aligns ALL dialogue segments without dropping R06 opening or cascading, and exports rich Run-level .docx colors/bold/sz21", async () => {
    const { scriptDoc, templateDocx } = await loadSample095();
    const rule = resolvePunctuationRule("越南语");

    const result = runScriptToArticle({
      langName: "越南语",
      rule,
      templateDocx,
      scriptDoc,
    });

    expect(result.stats.totalRows).toBe(20);
    // Title with episode prefix 95.
    expect(result.rows[0].targetAfter).toContain("95. Theo đuổi");

    // Dialogue & mixed narration rows must ALL have 0 missing gaps
    for (const ri of [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 18, 19]) {
      expect(result.rows[ri].targetAfter.trim().length, `Row ${ri} must be aligned`).toBeGreaterThan(20);
    }

    // Critical regression: R05 must NOT swallow R06's opening lines, and R06 must include its closing line!
    expect(result.rows[6].targetAfter.startsWith("Có lần, chị cả của tôi")).toBe(true);
    expect(result.rows[6].targetAfter).toContain("[待云端单篇补摘神话]");
    expect(result.rows[6].targetAfter).toContain("Đối mặt với đủ loại việc ác của các ngươi");
    expect(result.rows[6].targetAfter).toContain("ngày nào cũng phải về nhà");

    // Critical regression: R19 must include closing lines through the final sentence
    expect(result.rows[19].targetAfter).toContain("Tạ ơn Đức Chúa Trời vì sự cứu rỗi của Ngài!");

    // Offline standalone citation R16 must NOT falsely report matched
    expect(result.rows[16].status).toBe("warning");

    // Export 3-col docx and inspect XML run-level styles
    const outDocxBytes = await exportWorkflowResultToDocx(result);
    const reparsed = await parseRichDocx(outDocxBytes);
    expect(reparsed.tableColumnCount).toBe(3);

    // R00 title: blue + bold + sz 28 + Times New Roman
    const r0Runs = reparsed.rows[0].cells[2].paragraphs.flatMap((p) => p.runs);
    expect(r0Runs.some((r) => isBlueColor(r.color) && r.bold && r.szHalfPt === 28 && r.font === "Times New Roman")).toBe(true);

    // R02 dialogue: black narration + TWO blue non-bold idioms ("tình yêu là trên hết", "tay trong tay cùng già đi")
    const r2Runs = reparsed.rows[2].cells[2].paragraphs.flatMap((p) => p.runs);
    const r2BlueIdioms = r2Runs.filter((r) => isBlueColor(r.color) && !r.bold && r.szHalfPt === 24);
    expect(r2BlueIdioms.length).toBeGreaterThanOrEqual(2);
    expect(r2Runs.some((r) => !isBlueColor(r.color) && !r.bold && r.szHalfPt === 24)).toBe(true);

    // R05, R06, R08, R10 mixed paragraphs: must contain black narration + blue non-bold quotes/prefix + blue BOLD body + blue non-bold sz=21 citation
    for (const ri of [5, 6, 8, 10]) {
      const cellRuns = reparsed.rows[ri].cells[2].paragraphs.flatMap((p) => p.runs);
      expect(cellRuns.some((r) => !isBlueColor(r.color) && !r.bold && r.szHalfPt === 24), `R${ri} black dialogue`).toBe(true);
      expect(cellRuns.some((r) => isBlueColor(r.color) && !r.bold && r.szHalfPt === 24), `R${ri} blue non-bold prefix/quotes`).toBe(true);
      expect(cellRuns.some((r) => isBlueColor(r.color) && Boolean(r.bold) && r.szHalfPt === 24), `R${ri} blue bold God's words`).toBe(true);
      expect(cellRuns.some((r) => isBlueColor(r.color) && !r.bold && r.szHalfPt === 21), `R${ri} blue sz=21 citation`).toBe(true);
      expect(cellRuns.every((r) => r.font === "Times New Roman"), `R${ri} Times New Roman`).toBe(true);
    }

    // R16 standalone citation: blue non-bold sz=21
    const r16Runs = reparsed.rows[16].cells[2].paragraphs.flatMap((p) => p.runs);
    expect(r16Runs.every((r) => isBlueColor(r.color) && !r.bold && r.szHalfPt === 21)).toBe(true);
  });

  it("populates God's words and citations from loaded cloud catalog with exact bold/color/sz21 formatting", async () => {
    const { scriptDoc, templateDocx } = await loadSample095();
    const rule = resolvePunctuationRule("越南语");

    const mockCatalog: LanguageCatalog = {
      langName: "越南语",
      rule,
      godSaysText: "Đức Chúa Trời Toàn Năng phán:",
      commonFixedTerms: new Map([["神说：", "Đức Chúa Trời phán:"]]),
      citations: [],
      articles: [
        {
          zhTitle: "传福音是所有信神之人义不容辞的本分",
          enTitle: "Spreading the Gospel Is the Duty That All Believers Must Strive to Fulfill",
          targetTitle: "Rao truyền phúc âm là bổn phận tất yếu",
          docUrl: "doc://evangelism",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・传福音是所有信神之人义不容辞的本分》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・传福音是所有信神之人义不容辞的本分》",
          targetCite: "– Rao truyền phúc âm là bổn phận tất yếu",
          targetBracketCite: "(Rao truyền phúc âm là bổn phận tất yếu, Lời, Quyển 3)",
        },
        {
          zhTitle: "神的作工、神的性情与神自己　三",
          enTitle: "God’s Work, God’s Disposition, and God Himself III",
          targetTitle: "Công tác của Đức Chúa Trời (Phần 3)",
          docUrl: "doc://work3",
          zhSubtitleCite: "——《话・卷二　关于认识神・神的作工、神的性情与神自己　三》",
          zhBracketCite: "《话・卷二　关于认识神・神的作工、神的性情与神自己　三》",
          targetCite: "– Công tác của Đức Chúa Trời, Tâm tính của Đức Chúa Trời và Chính Đức Chúa Trời III",
          targetBracketCite: "(Công tác của Đức Chúa Trời III)",
        },
      ],
      articleDocsCache: new Map([
        [
          "doc://evangelism",
          [
            {
              chinese: "你担任着扩展福音工作的重要角色，你不经神许可，擅自逃离岗位做了逃兵，这是最严重的过犯，这是不是属于背叛神的行为？",
              english: "If you play an important role in expanding the work of the gospel and desert your post without God’s permission, becoming a deserter, this is the most serious transgression. Is this not an act of betrayal against God?",
              target: "Nếu ngươi đóng vai trò quan trọng trong việc mở rộng công tác phúc âm mà không được phép của Đức Chúa Trời đã tự ý rời bỏ vị trí, làm kẻ đào ngũ, thì đây là sự vi phạm nghiêm trọng nhất. Đây chẳng phải là hành vi phản bội Đức Chúa Trời sao?",
            },
          ],
        ],
      ]),
      bibleEntries: [],
      idioms: [],
      hymns: [
        {
          zhTitle: "让神走进你的内心",
          enTitle: "Let God Enter Your Heart",
          targetTitle: "Hãy để Đức Chúa Trời bước vào lòng ngươi",
          lines: [
            {
              chinese: "1　你的心向神打开，神才能走进你的内心；神走进你的内心，你才能看到神的所有所是，你才能看到神对你的心意。到那个时候，你就发现神的一切是多么的可贵，神的所有所是是多么值得人宝爱，相比之下你身边的人、事、物，甚至你的亲人、你的伴侣、你所爱的东西对你来说是多么的不值得一提，多么的渺小、卑贱；你会觉得任何物质的东西都不能再吸引你，都不能让你再为它付出任何代价；你会在神的卑微中看到神的高大、看到神的至高无上。",
              english: "1  Only when you open up your heart to God can He enter it.",
              target: "1  Chỉ khi ngươi mở lòng với Đức Chúa Trời, Ngài mới có thể bước vào lòng ngươi; khi Ngài bước vào lòng ngươi, ngươi mới thấy được mọi sự Ngài có và là.",
            },
          ],
        },
      ],
      lordsPrayer: [],
      rosterEntries: [],
    };

    const result = runScriptToArticle({
      langName: "越南语",
      rule,
      templateDocx,
      scriptDoc,
      catalog: mockCatalog,
    });

    // R05 should contain the Vietnamese God's words + Vietnamese bracket citation without placeholder
    expect(result.rows[5].targetAfter).toContain("Nếu ngươi đóng vai trò quan trọng");
    expect(result.rows[5].targetAfter).toContain("(Rao truyền phúc âm là bổn phận tất yếu, Lời, Quyển 3)");
    expect(result.rows[5].targetAfter).not.toContain("[待");

    // R16 standalone citation uses dash version from catalog
    expect(result.rows[16].status).toBe("matched");
    expect(result.rows[16].targetAfter).toBe(
      "– Công tác của Đức Chúa Trời, Tâm tính của Đức Chúa Trời và Chính Đức Chúa Trời III",
    );

    // Export and verify R14 hymn number is blue non-bold while hymn lyrics are blue bold
    const outDocxBytes = await exportWorkflowResultToDocx(result);
    const reparsed = await parseRichDocx(outDocxBytes);
    const r14Runs = reparsed.rows[14].cells[2].paragraphs.flatMap((p) => p.runs);
    expect(r14Runs[0].text.trim()).toBe("1");
    expect(isBlueColor(r14Runs[0].color) && !r14Runs[0].bold).toBe(true);
    expect(isBlueColor(r14Runs[1].color) && Boolean(r14Runs[1].bold)).toBe(true);
  });

  it("classifies Slovak mixed_god_words, author, embedded mid-quote Bible refs, and consecutive quotes accurately", async () => {
    const skDir = path.join(SAMPLES_ROOT, "1剧转文", "斯洛伐克");
    const skSheets = await readXlsxAllSheets(
      new Uint8Array(fs.readFileSync(path.join(skDir, "47-斯洛伐克-353《为什么总怕别人比我好》20261021.xlsx"))),
    );
    const skScript = gridToScriptDocument(skSheets[0].name, skSheets[0].rows);
    const skBase = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(skDir, "中英X_台前三_88_为什么总怕别人比我好_20250922.docx"))),
    );
    const skHuman = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(skDir, "人工-中英X_台前三_88_为什么总怕别人比我好_20250922 (1).docx"))),
    );
    const skRule = resolvePunctuationRule("斯洛伐克语");

    const res = runScriptToArticle({
      langName: "斯洛伐克语",
      rule: skRule,
      templateDocx: skBase,
      scriptDoc: skScript,
    });

    expect(res.rows.map((r) => r.semantic)).toEqual([
      "title",
      "author",
      "dialogue",
      "dialogue",
      "mixed_god_words",
      "mixed_god_words",
      "mixed_god_words",
      "mixed_god_words",
    ]);

    // Subtitle "//" break marker stripped in Row 1 title, matching human output
    expect(res.rows[0].targetAfter).toBe(skHuman.rows[0].cells[2].text);
    expect(res.rows[0].targetAfter).not.toContain("//");

    // Dialogue rows 3 & 4 match human text 100%
    expect(res.rows[2].targetAfter).toBe(skHuman.rows[2].cells[2].text);
    expect(res.rows[3].targetAfter).toBe(skHuman.rows[3].cells[2].text);

    // Row 5 preserves opening narration, two separate quote placeholders + citations, and closing narration
    expect(res.rows[4].targetAfter.startsWith("Neskôr som začala uvažovať")).toBe(true);
    expect(res.rows[4].targetAfter.endsWith("Bola som taká sebecká!")).toBe(true);
    expect((res.rows[4].targetAfter.match(/\[待云端单篇补摘神话\]/g) || []).length).toBe(2);

    // Row 6 keeps quote 1 unified across embedded (太7:22-23) and marks inline (太7:23) as a Bible placeholder
    expect(res.rows[5].targetAfter.startsWith("Neskôr, keď sa jedna sestra")).toBe(true);
    expect((res.rows[5].targetAfter.match(/\[待云端单篇补摘神话\]/g) || []).length).toBe(1);
    expect(res.rows[5].targetAfter).toContain("[待圣经库补齐经文]");
    expect(res.rows[5].targetAfter.endsWith("a prosila Ho o vedenie.")).toBe(true);

    // Rows 7 & 8 keep opening and closing human narration intact with zero cursor drift
    expect(res.rows[6].targetAfter.startsWith("Jedného dňa som nabrala odvahu")).toBe(true);
    expect(res.rows[7].targetAfter.endsWith("Bohu vďaka!")).toBe(true);
  });
});
