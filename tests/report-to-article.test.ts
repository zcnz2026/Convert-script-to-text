import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { parseRichDocx } from "../src/docx/docx-model";
import { gridToScriptDocument, readCsvGrid } from "../src/docx/script-table-reader";
import { runReportToArticle } from "../src/workflows/report-to-article";
import { exportWorkflowResultToDocx } from "../src/workflows/shared-helpers";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");

const HAS_REPORT_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "3报道转文"));

describe.runIf(HAS_REPORT_SAMPLES)("Workflow 3: 报道转文 (report-to-article)", () => {
  it("processes 1专访 Arabic sample with female host prefix (المضيفة:) and [ملاحظة]", async () => {
    const dir = path.join(SAMPLES_ROOT, "3报道转文", "1专访");
    const csvText = fs.readFileSync(
      path.join(dir, "剧本-20-阿语-16《专访美国精神医学专家琳达・卡拉汉博士》20261016 - Script.csv"),
      "utf-8",
    );
    const scriptDoc = gridToScriptDocument("interview.csv", readCsvGrid(csvText));
    const zhEnDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "中英稿-中英X_16_专访美国琳达·卡拉汉医学博士_20261021.docx"))),
    );
    const rule = resolvePunctuationRule("阿拉伯语");

    const result = runReportToArticle({
      reportKind: "interview",
      langName: "阿拉伯语",
      rule,
      hostGender: "female",
      zhEnDocx,
      scriptDoc,
    });

    expect(result.isRtl).toBe(true);
    expect(result.stats.matchedCount + result.stats.warningCount).toBeGreaterThan(20);

    // Row 3 is 【主持人】 in zhEnDocx -> should have female Arabic host prefix المضيفة:
    const hostRow = result.rows[3];
    expect(hostRow.targetAfter).toContain("المضيفة:");

    const outBytes = await exportWorkflowResultToDocx(result);
    const reparsed = await parseRichDocx(outBytes);
    expect(reparsed.rows[3].cells[2].text).toContain("المضيفة:");
  });

  it("processes 2教会生活 and 3迫害报道 Arabic samples cleanly", async () => {
    const churchDir = path.join(SAMPLES_ROOT, "3报道转文", "2教会生活");
    const churchCsv = fs.readFileSync(
      path.join(
        churchDir,
        "剧本-20-阿语-33《贝宁・阿波美-卡拉维全能神教会的经历见证：实行真理才能解决败坏性情》20260920 - Script净稿.csv",
      ),
      "utf-8",
    );
    const churchDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(
          path.join(
            churchDir,
            "中英稿-中英X_33_贝宁・阿波美-卡拉维全能神教会的经历见证：实行真理才能解决败坏性情_20260919.docx",
          ),
        ),
      ),
    );
    const rule = resolvePunctuationRule("阿拉伯语");
    const resChurch = runReportToArticle({
      reportKind: "church_life",
      langName: "阿拉伯语",
      rule,
      hostGender: "auto",
      zhEnDocx: churchDocx,
      scriptDoc: gridToScriptDocument("church.csv", readCsvGrid(churchCsv)),
    });
    expect(resChurch.stats.matchedCount + resChurch.stats.warningCount).toBeGreaterThan(15);

    const persDir = path.join(SAMPLES_ROOT, "3报道转文", "3迫害报道");
    const persCsv = fs.readFileSync(
      path.join(persDir, "剧本-20-阿语-30《基督徒夫妇惨遭中共残酷迫害》20261005 - Script.csv"),
      "utf-8",
    );
    const persDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(persDir, "中英稿-中英X_30_基督徒夫妇惨遭中共残酷迫害_20261003.docx"))),
    );
    const resPers = runReportToArticle({
      reportKind: "persecution",
      langName: "阿拉伯语",
      rule,
      hostGender: "male",
      zhEnDocx: persDocx,
      scriptDoc: gridToScriptDocument("pers.csv", readCsvGrid(persCsv)),
    });
    expect(resPers.stats.matchedCount).toBeGreaterThan(20);
  });
});
