import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { LanguageCatalog } from "../src/catalog/catalog-types";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { parseRichDocx } from "../src/docx/docx-model";
import { runExtractScriptureDoc, runExtractScriptureYtb } from "../src/workflows/extract-scripture";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");

const HAS_ES_DOC_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "4摘神话摘圣经章节"));

describe("Workflow 4: 摘神话摘圣经章节 (extract-scripture)", () => {
  it.runIf(HAS_ES_DOC_SAMPLES)("accurately separates scripture/citation/mixed rows from pure human narration (including blue headings) on the real Ukraine Dnipro docx", async () => {
    const dir = path.join(SAMPLES_ROOT, "4摘神话摘圣经章节", "交通或报道里的");
    const baseDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(
          path.join(
            dir,
            "底稿-中英X_36_乌克兰・第聂伯罗全能神教会的经历见证：战火中经历神的话语　在风雨中成长_20261011 (2).docx",
          ),
        ),
      ),
    );
    const finalDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(
          path.join(
            dir,
            "对比最终稿-中英X_36_乌克兰・第聂伯罗全能神教会的经历见证：战火中经历神的话语　在风雨中成长_20261011 (3).docx",
          ),
        ),
      ),
    );

    const rule = resolvePunctuationRule("老挝语");
    const result = runExtractScriptureDoc({
      mode: "fellowship_doc",
      langName: "老挝语",
      rule,
      baseDocx,
    });

    expect(result.rows.length).toBe(finalDocx.rows.length);

    // Every row that was left empty in the real ground-truth finalDocx col 2 MUST be skipped with targetAfter === ""
    for (let i = 0; i < finalDocx.rows.length; i += 1) {
      const expectedCol2 = finalDocx.rows[i].cells[2]?.text.trim() ?? "";
      const predicted = result.rows[i];
      if (!expectedCol2) {
        expect(predicted.status, `Row ${i} (${predicted.chinese.slice(0, 30)}) should be skipped`).toBe("skipped");
        expect(predicted.targetAfter).toBe("");
      } else {
        expect(predicted.status, `Row ${i} (${predicted.chinese.slice(0, 30)}) should NOT be skipped`).not.toBe("skipped");
      }
    }
  });

  it("formats Polish YTB excerpt rows stripping parentheses on standalone citations and applying Polish quotes", () => {
    const plRule = resolvePunctuationRule("波兰语");
    const mockCatalog: LanguageCatalog = {
      langName: "波兰语",
      rule: plRule,
      godSaysText: "Bóg Wszechmogący mówi:",
      commonFixedTerms: new Map(),
      citations: [],
      articles: [
        {
          zhTitle: "基督起初的发表・第五篇",
          enTitle: "Utterances of Christ in the Beginning, Chapter 5",
          targetTitle: "Wypowiedzi Chrystusa na początku, rozdz. 5",
          docUrl: "mock://ch5",
          zhSubtitleCite: "——《话・卷一　神的显现与作工・基督起初的发表・第五篇》",
          zhBracketCite: "《话・卷一　神的显现与作工・基督起初的发表・第五篇》",
          targetCite: "Wypowiedzi Chrystusa na początku, rozdz. 5, w: Słowo, t. 1",
          targetBracketCite: "(Wypowiedzi Chrystusa na początku, rozdz. 5, w: Słowo, t. 1)",
        },
      ],
      articleDocsCache: new Map([
        [
          "mock://ch5",
          [
            {
              chinese: "国度的前景无限，积极等候，日子却不会太远。",
              english: "The prospects of the kingdom are boundless; be proactive in waiting, for the day will not be far off.",
              target: "Perspektywy królestwa są bezgraniczne. Zachowajmy czujność, czekając. Ten dzień nie może być zbyt odległy.",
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
      ["序号", "日期", "中文", "英文最终版", "备注", "提取", "摘自", "g", "外文摘自", "链接", "一道"],
      [
        "1",
        "",
        "全能神说：“国度的前景无限，积极等候，日子却不会太远。”——《话・卷一　神的显现与作工・基督起初的发表・第五篇》",
        'Almighty God says: "The prospects of the kingdom are boundless..."',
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
      catalog: mockCatalog,
    });

    expect(res.rows.length).toBe(1);
    const out = res.rows[0].targetAfter;
    expect(out).toContain("Bóg Wszechmogący mówi:");
    expect(out).toContain("„Perspektywy królestwa");
    expect(out).toContain("”");
    // Polish standalone citation strips outer parentheses
    expect(out).toContain("Wypowiedzi Chrystusa na początku, rozdz. 5, w: Słowo, t. 1");
    expect(out).not.toContain("(Wypowiedzi Chrystusa");
  });
});
