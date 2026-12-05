import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { parseRichDocx } from "../src/docx/docx-model";
import { buildUpdatedDocx } from "../src/docx/docx-writer";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");

const HAS_DOCX_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "1剧转文"));

describe.runIf(HAS_DOCX_SAMPLES)("Rich DOCX parser & writer with comments", () => {
  it("parses a real 2-column docx with colors, font sizes, and existing comments, then expands to 3 columns and injects new comments", async () => {
    const samplePath = path.join(
      SAMPLES_ROOT,
      "1剧转文",
      "中英X_台前九_95_追求婚姻美满就能得到幸福吗_20260424_20260312.docx",
    );
    const bytes = new Uint8Array(fs.readFileSync(samplePath));
    const doc = await parseRichDocx(bytes);

    expect(doc.tableColumnCount).toBe(2);
    expect(doc.rows.length).toBe(20);
    expect(doc.comments.length).toBe(3);
    expect(doc.rows[0].cells[0].hasBlue).toBe(true);
    expect(doc.rows[0].cells[0].hasBold).toBe(true);
    expect(doc.rows[0].cells[0].maxSzHalfPt).toBe(28);

    const outBytes = await buildUpdatedDocx(
      doc,
      [
        {
          rowIndex: 0,
          col2: { text: "95. Tiêu đề thử nghiệm", isBlue: true, isBold: true, szHalfPt: 28 },
        },
        {
          rowIndex: 8,
          col2: { text: "Đức Chúa Trời phán thử nghiệm", isBlue: true, isBold: true, szHalfPt: 24 },
        },
      ],
      [
        {
          rowIndex: 8,
          colIndex: 2,
          text: "测试新增批注：需核对截取边界",
        },
      ],
      { expandTo3Columns: true },
    );

    const reparsed = await parseRichDocx(outBytes);
    expect(reparsed.tableColumnCount).toBe(3);
    expect(reparsed.rows.length).toBe(20);
    expect(reparsed.rows[0].cells[2].text).toBe("95. Tiêu đề thử nghiệm");
    expect(reparsed.rows[0].cells[2].hasBlue).toBe(true);
    expect(reparsed.rows[8].cells[2].text).toBe("Đức Chúa Trời phán thử nghiệm");
    expect(reparsed.comments.length).toBe(4);
    expect(reparsed.comments.some((c) => c.text.includes("测试新增批注"))).toBe(true);
  });

  it("creates comments.xml cleanly on a docx that originally has zero comments", async () => {
    const samplePath = path.join(
      SAMPLES_ROOT,
      "3报道转文",
      "1专访",
      "中英稿-中英X_16_专访美国琳达·卡拉汉医学博士_20261021.docx",
    );
    const bytes = new Uint8Array(fs.readFileSync(samplePath));
    const doc = await parseRichDocx(bytes);
    expect(doc.comments.length).toBe(0);

    const outBytes = await buildUpdatedDocx(
      doc,
      [{ rowIndex: 3, col2: { text: "المضيفة: مرحبا", rtl: true } }],
      [{ rowIndex: 3, colIndex: 2, text: "已替换主持人前缀" }],
    );

    const reparsed = await parseRichDocx(outBytes);
    expect(reparsed.comments.length).toBe(1);
    expect(reparsed.comments[0].text).toBe("已替换主持人前缀");
    expect(reparsed.rows[3].cells[2].text).toBe("المضيفة: مرحبا");
  });
});
