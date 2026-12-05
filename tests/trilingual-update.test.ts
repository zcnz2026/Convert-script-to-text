import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { ArticleParagraph, LanguageCatalog } from "../src/catalog/catalog-types";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { extractStyledSegmentsFromRow, parseRichDocx, type DocxRun, type RichDocxDocument } from "../src/docx/docx-model";
import { buildUpdatedDocx } from "../src/docx/docx-writer";
import { packZipEntries } from "../src/docx/zip-codec";
import { gridToScriptDocument, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { exportWorkflowResultToDocx } from "../src/workflows/shared-helpers";
import { runTrilingualUpdate } from "../src/workflows/trilingual-update";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");
const HAS_TU_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "2三语更新"));

async function makeSynthetic3ColDocx(
  rowsSpec: Array<{ c0: DocxRun[]; c1: DocxRun[]; c2: DocxRun[] }>,
  row0CommentText?: string,
): Promise<RichDocxDocument> {
  const enc = new TextEncoder();
  const baseXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:body><w:tbl><w:tblGrid><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/><w:gridCol w:w="4800"/></w:tblGrid>` +
    rowsSpec
      .map(
        () =>
          `<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr>`,
      )
      .join("") +
    `</w:tbl></w:body></w:document>`;
  const entries = new Map<string, Uint8Array>([
    ["word/document.xml", enc.encode(baseXml)],
    [
      "[Content_Types].xml",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`,
      ),
    ],
    [
      "word/_rels/document.xml.rels",
      enc.encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
      ),
    ],
  ]);
  const emptyDoc = await parseRichDocx(await packZipEntries(entries, true));
  const built = await buildUpdatedDocx(
    emptyDoc,
    rowsSpec.map((r, rowIndex) => ({
      rowIndex,
      col0: { runs: r.c0 },
      col1: { runs: r.c1 },
      col2: { runs: r.c2 },
    })),
    row0CommentText ? [{ rowIndex: 0, colIndex: 1, text: row0CommentText }] : [],
  );
  return parseRichDocx(built);
}

describe("Workflow 2: synthetic CI unit & regression coverage", () => {
  it("crops head conjunctions, mid-quote ellipses, and intra-sentence tail clauses while preserving nested-paren citations and 3-column styles", async () => {
    const frRule = resolvePunctuationRule("法语");
    const oldDoc = await makeSynthetic3ColDocx([
      {
        c0: [{ text: "见证标题", color: "0000FF", bold: true, szHalfPt: 28 }],
        c1: [{ text: "Testimony Title", color: "0000FF", bold: true, szHalfPt: 28 }],
        c2: [{ text: "Titre du témoignage", color: "0000FF", bold: true, szHalfPt: 28 }],
      },
      {
        c0: [
          { text: "我看到这段话：" },
          { text: "“", color: "0000FF" },
          { text: "信实的人总是坚持原则，临到难处绝不退缩。……因此你们应当追求光明正大的道路。", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷六　追求原则（十九）》", color: "0000FF", szHalfPt: 21 },
          { text: "看完后我很受感动。" },
        ],
        c1: [
          { text: "I read this passage: " },
          { text: "“", color: "0000FF" },
          {
            text: "Honest people always uphold principles, never retreating at all. … Therefore you ought to pursue an upright path.",
            color: "0000FF",
            bold: true,
          },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 6. Pursuing Principles (19))", color: "0000FF", szHalfPt: 21 },
          { text: ". ", color: "0000FF" },
          { text: "After reading, I felt deeply moved." },
        ],
        c2: [
          { text: "J’ai lu ce passage : « " },
          {
            text: "Les gens honnêtes maintiennent toujours les principes, sans reculer. […] Donc vous devez suivre un chemin droit",
            color: "0000FF",
            bold: true,
          },
          { text: " » " },
          { text: "(La Parole, vol. 6 : Poursuivre les principes (19))", color: "FF0000", szHalfPt: 21 },
          { text: ". Après la lecture, j’ai été très ému." },
        ],
      },
      {
        c0: [
          { text: "我想起一句提醒，" },
          { text: "“", color: "0000FF" },
          { text: "若错失良机，你将终生懊悔", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "，于是立刻行动起来。" },
        ],
        c1: [
          { text: "I recalled a reminder: " },
          { text: "“", color: "0000FF" },
          { text: "If you miss this chance, you will have lifelong regret", color: "0000FF", bold: true },
          { text: ".” ", color: "0000FF" },
          { text: "So I acted right away." },
        ],
        c2: [
          { text: "Je me suis rappelé un rappel : " },
          { text: "«", color: "0000FF" },
          { text: " Si tu rates cette chance, tu le regretteras toute ta vie", color: "0000FF", bold: true },
          { text: ". »", color: "0000FF" },
          { text: " J’ai donc agi aussitôt." },
        ],
      },
    ]);

    const baseDoc = await makeSynthetic3ColDocx([
      {
        c0: oldDoc.rows[0].cells[0].paragraphs[0].runs,
        c1: oldDoc.rows[0].cells[1].paragraphs[0].runs,
        c2: [],
      },
      {
        c0: oldDoc.rows[1].cells[0].paragraphs[0].runs,
        c1: oldDoc.rows[1].cells[1].paragraphs[0].runs,
        c2: [],
      },
      {
        c0: oldDoc.rows[2].cells[0].paragraphs[0].runs,
        c1: oldDoc.rows[2].cells[1].paragraphs[0].runs,
        c2: [],
      },
    ]);
    // Attach editorial comment to row 1 (first body row)
    const baseDocWithComment = await parseRichDocx(
      await buildUpdatedDocx(baseDoc, [], [
        {
          rowIndex: 1,
          colIndex: 1,
          text: "人称已修改：改前：They always uphold principles, 改后：Honest people always uphold principles",
        },
      ]),
    );

    const cat: LanguageCatalog = {
      langName: "法语",
      rule: frRule,
      godSaysText: "Dieu Tout-Puissant dit :",
      commonFixedTerms: new Map(),
      citations: [],
      hymns: [],
      bibleEntries: [],
      idioms: [],
      lordsPrayer: [],
      rosterEntries: [],
      articles: [
        {
          zhTitle: "追求原则（十九）",
          enTitle: "Pursuing Principles (19)",
          targetTitle: "Poursuivre les principes (19)",
          docUrl: "https://docs.google.com/document/d/syn_19/edit",
          zhSubtitleCite: "——《话・卷六　追求原则（十九）》",
          zhBracketCite: "《话・卷六　追求原则（十九）》",
          targetCite: "– La Parole, vol. 6 : Poursuivre les principes (19)",
          targetBracketCite: "(La Parole, vol. 6 : Poursuivre les principes (19)).",
        },
        {
          zhTitle: "珍惜机会",
          enTitle: "Cherish the Chance",
          targetTitle: "Chérir la chance",
          docUrl: "https://docs.google.com/document/d/syn_chance/edit",
          zhSubtitleCite: "——《话・卷一　珍惜机会》",
          zhBracketCite: "《话・卷一　珍惜机会》",
          targetCite: "– La Parole, vol. 1 : Chérir la chance",
          targetBracketCite: "(La Parole, vol. 1 : Chérir la chance).",
        },
      ],
      articleDocsCache: new Map([
        [
          "https://docs.google.com/document/d/syn_19/edit",
          [
            {
              chinese: "另外，他们总是坚持原则，临到难处绝不退缩。这是中间被省略的一整句解释。因此你们应当追求光明正大的道路。",
              english:
                "Furthermore, they always uphold principles, never retreating at all. This is a middle omitted sentence. Therefore you ought to pursue a bright and upright path.",
              target:
                "En outre, ils maintiennent toujours les principes, sans jamais reculer du tout. Ceci est une phrase omise au milieu. Par conséquent, vous devez poursuivre un chemin lumineux et droit.",
            },
          ],
        ],
        [
          "https://docs.google.com/document/d/syn_chance/edit",
          [
            {
              chinese: "若错失良机，你将终生懊悔，正如古人失去祝福而后悔莫及一样。",
              english:
                "If you miss this chance, you will have lifelong regret, just as the ancients lost their blessing and regretted it deeply.",
              target:
                "Si tu laisses passer cette chance, tu le regretteras toute ta vie, tout comme les anciens ont perdu leur bénédiction et l’ont regretté amèrement.",
            },
          ],
        ],
      ]),
    };

    const res = runTrilingualUpdate({
      mode: "scripture_only",
      langName: "法语",
      rule: frRule,
      oldTrilingualDocx: oldDoc,
      zhEnBaseDocx: baseDocWithComment,
      catalog: cat,
    });

    // Row 2 (index 1): Kept human narration + preserved `Les gens honnêtes...` subject modification + updated rest + `[…]` + single nested-paren citation!
    expect(res.rows[1].targetAfter).toBe(
      "J’ai lu ce passage : « Les gens honnêtes maintiennent toujours les principes, sans jamais reculer du tout. […] Par conséquent, vous devez poursuivre un chemin lumineux et droit » (La Parole, vol. 6 : Poursuivre les principes (19)). Après la lecture, j’ai été très ému.",
    );
    // Row 3 (index 2): Cropped trailing clause `, tout comme les anciens...` and kept `. »` inside uncited French sentence!
    expect(res.rows[2].targetAfter).toBe(
      "Je me suis rappelé un rappel : « Si tu laisses passer cette chance, tu le regretteras toute ta vie. » J’ai donc agi aussitôt.",
    );

    const exported = await parseRichDocx(await exportWorkflowResultToDocx(res));
    expect(exported.rows[1].cells[0].hasBlue).toBe(true);
    expect(exported.rows[1].cells[1].hasBlue).toBe(true);
    expect(exported.rows[1].cells[2].hasBlue).toBe(true);
  });

  it("updates rewritten first sentences, mid-paragraph insertions, and offline mixed_god_words dialogues in Mode B without losing blue scripture", async () => {
    const frRule = resolvePunctuationRule("法语");
    const oldDoc = await makeSynthetic3ColDocx([
      {
        c0: [{ text: "测试标题", color: "0000FF", bold: true, szHalfPt: 28 }],
        c1: [{ text: "Test Title", color: "0000FF", bold: true, szHalfPt: 28 }],
        c2: [{ text: "Titre de test", color: "0000FF", bold: true, szHalfPt: 28 }],
      },
      {
        c0: [{ text: "第一句旧台词。第二句保持不变。" }],
        c1: [{ text: "Old first line. Second line stays the same." }],
        c2: [{ text: "Ancienne première phrase. La deuxième phrase reste identique." }],
      },
      {
        c0: [
          { text: "混合段旧开头。" },
          { text: "“", color: "0000FF" },
          { text: "凡事寻求真理。", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷一　实行》", color: "0000FF", szHalfPt: 21 },
          { text: "混合段结尾保持。" },
        ],
        c1: [
          { text: "Old mixed intro. " },
          { text: "“", color: "0000FF" },
          { text: "Seek truth in all things.", color: "0000FF", bold: true },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 1. Practice)", color: "0000FF", szHalfPt: 21 },
          { text: ". ", color: "0000FF" },
          { text: "Mixed ending stays." },
        ],
        c2: [
          { text: "Ancienne intro mixte. " },
          { text: "« ", color: "0000FF" },
          { text: "Cherchez la vérité en toutes choses", color: "0000FF", bold: true },
          { text: " » ", color: "0000FF" },
          { text: "(La Parole, vol. 1 : La pratique)", color: "0000FF", szHalfPt: 21 },
          { text: ". ", color: "0000FF" },
          { text: "La fin mixte reste." },
        ],
      },
    ]);

    const grid = [
      ["Line", "In Time", "Out Time", "Character", "Chinese", "English", "最终稿", "2026改前", "备注", "说明", "筛选"],
      ["0.0", "", "", "Title", "测试标题", "Test Title", "Titre de test", "", "", "", "标题"],
      ["1.0", "", "", "Role", "全新改写的第一句台词。", "Brand new first line.", "Toute nouvelle première phrase.", "Old", "", "", ""],
      ["1.5", "", "", "Role", "中间新增的补充句。", "Newly inserted middle sentence.", "Phrase médiane ajoutée.", "Old", "", "", ""],
      ["2.0", "", "", "Role", "第二句保持不变。", "Second line stays the same.", "La deuxième phrase reste identique.", "Old", "", "", ""],
      ["3.0", "", "", "Role", "混合段全新开头。", "New mixed intro.", "Nouvelle intro mixte.", "Old", "", "", ""],
      ["4.0", "", "", "朗诵", "“凡事寻求真理。”", "“Seek truth in all things.”", "No need to translate", "", "", "", "神的话"],
      ["5.0", "", "", "Role", "混合段结尾保持。", "Mixed ending stays.", "La fin mixte reste.", "Old", "", "", ""],
    ];
    const scriptDoc = gridToScriptDocument("Script书稿分行稿", grid);

    // Offline Mode B (no catalog loaded!)
    const resOffline = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      langName: "法语",
      rule: frRule,
      oldTrilingualDocx: oldDoc,
      zhEnBaseDocx: oldDoc,
      newScriptDoc: scriptDoc,
    });

    expect(resOffline.rows[1].targetAfter).toBe(
      "Toute nouvelle première phrase. Phrase médiane ajoutée. La deuxième phrase reste identique.",
    );
    expect(resOffline.rows[2].targetAfter).toBe(
      "Nouvelle intro mixte. « Cherchez la vérité en toutes choses » (La Parole, vol. 1 : La pratique). La fin mixte reste.",
    );

    const roundDoc = await parseRichDocx(await exportWorkflowResultToDocx(resOffline));
    expect(roundDoc.rows[2].cells[0].text).toContain("混合段全新开头。");
    expect(roundDoc.rows[2].cells[0].hasBlue).toBe(true);
    expect(roundDoc.rows[2].cells[1].hasBlue).toBe(true);
    expect(roundDoc.rows[2].cells[2].hasBlue).toBe(true);
  });
});

describe.runIf(HAS_TU_SAMPLES)("Workflow 2: 三语更新 local reference verification (samples 18 & 67)", () => {
  it("matches human reference 对比最终稿 across all 9 rows of French sample 18 in scripture_only mode", async () => {
    const dir = path.join(SAMPLES_ROOT, "2三语更新", "只更新三语神话和摘自：");
    const oldDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "旧稿-中英法_18 在险境中坚守本分_20250130.docx"))),
    );
    const baseDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "中英底稿-中英X_台前五_18 在险境中坚守本分_20250529.docx"))),
    );
    const finDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "对比最终稿-中英法_台前五_18 在险境中坚守本分_20250529.docx"))),
    );
    const rule = resolvePunctuationRule("法语");

    const getFinGodBodies = (doc: RichDocxDocument, rIdx: number) => {
      const segs = extractStyledSegmentsFromRow(doc.rows[rIdx]);
      const runs = doc.rows[rIdx].cells[2].paragraphs.flatMap((p) => p.runs);
      const bodies: string[] = [];
      let cur = "";
      for (let i = 0; i < runs.length; i += 1) {
        const r = runs[i];
        if (r.bold) cur += r.text;
        else if (cur && /^\s*\([^()\n]{1,18}\)\s*$/.test(r.text) && runs[i + 1]?.bold) cur += r.text;
        else if (cur) {
          bodies.push(cur.trim());
          cur = "";
        }
      }
      if (cur) bodies.push(cur.trim());
      return { segs: segs.filter((s) => s.kind === "god_words_block"), bodies };
    };

    const r4Fin = getFinGodBodies(finDocx, 3);
    const r6Fin = getFinGodBodies(finDocx, 5);
    const r7Fin = getFinGodBodies(finDocx, 6);
    const r8Fin = getFinGodBodies(finDocx, 7);

    const r4PartsZh = (r4Fin.segs[0].bodyZh || "").split("……");
    const r4PartsEn = (r4Fin.segs[0].bodyEn || "").split(/\s*(?:…|\.\.\.)\s*/);
    const r4PartsFr = r4Fin.bodies[0].split(/\s*\[…\]\s*/);

    const fullR4: ArticleParagraph = {
      chinese: `${r4PartsZh[0]}中间省略句。${r4PartsZh[1] || ""}`,
      english: `${r4PartsEn[0]} Middle omitted sentence. ${r4PartsEn[1] || ""}`,
      target: `${r4PartsFr[0].replace(/^Le manque de loyauté des gens/, "Leur manque de loyauté")} Phrase omise. ${r4PartsFr[1] || ""}`,
    };
    const fullR6: ArticleParagraph = {
      chinese: `另外，${r6Fin.segs[0].bodyZh || ""}尾部多余句。`,
      english: `Furthermore, ${(r6Fin.segs[0].bodyEn || "")[0].toLowerCase()}${(r6Fin.segs[0].bodyEn || "").slice(1)}. Extra sentence.`,
      target: `En outre, ${r6Fin.bodies[0][0].toLowerCase()}${r6Fin.bodies[0].slice(1)}. Phrase en plus.`,
    };
    const fullR7Q1: ArticleParagraph = {
      chinese: `补充一点：${r7Fin.segs[0].bodyZh || ""}`,
      english: `There is something else to note, and that is that ${(r7Fin.segs[0].bodyEn || "")[0].toLowerCase()}${(r7Fin.segs[0].bodyEn || "").slice(1)}`,
      target: `Il y a un autre point à ajouter : ${r7Fin.bodies[0][0].toLowerCase()}${r7Fin.bodies[0].slice(1)}.`,
    };
    const fullR7Q2: ArticleParagraph = {
      chinese: `啊，${r7Fin.segs[1].bodyZh || ""}`,
      english: `Ah, ${(r7Fin.segs[1].bodyEn || "")[0].toLowerCase()}${(r7Fin.segs[1].bodyEn || "").slice(1)}`,
      target: `Ah, ${r7Fin.bodies[1][0].toLowerCase()}${r7Fin.bodies[1].slice(1)}.`,
    };
    const fullR8: ArticleParagraph = {
      chinese: `所以，${r8Fin.segs[0].bodyZh || ""}`,
      english: `Therefore, ${(r8Fin.segs[0].bodyEn || "")[0].toLowerCase()}${(r8Fin.segs[0].bodyEn || "").slice(1)}`,
      target: `Ainsi, ${r8Fin.bodies[0][0].toLowerCase()}${r8Fin.bodies[0].slice(1)}.`,
    };

    const catalog: LanguageCatalog = {
      langName: "法语",
      rule,
      godSaysText: "Dieu Tout-Puissant dit :",
      commonFixedTerms: new Map(),
      citations: [],
      hymns: [],
      bibleEntries: [],
      idioms: [],
      lordsPrayer: [],
      rosterEntries: [],
      articles: [
        {
          zhTitle: "怎样追求真理（十九）",
          enTitle: "How to Pursue the Truth (19)",
          targetTitle: "Comment poursuivre la vérité (19)",
          docUrl: "u_v6_19",
          zhSubtitleCite: "——《话・卷六　关于追求真理・怎样追求真理（十九）》",
          zhBracketCite: "《话・卷六　关于追求真理・怎样追求真理（十九）》",
          targetCite: "– La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (19)",
          targetBracketCite: "(La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (19)).",
        },
        {
          zhTitle: "第三部分",
          enTitle: "Part Three",
          targetTitle: "Troisième partie",
          docUrl: "u_v3_p3",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・第三部分》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・第三部分》",
          targetCite: "– La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie",
          targetBracketCite: "(La Parole, vol. 3 : Discours de Christ des derniers jours, Troisième partie).",
        },
        {
          zhTitle: "怎样追求真理（四）",
          enTitle: "How to Pursue the Truth (4)",
          targetTitle: "Comment poursuivre la vérité (4)",
          docUrl: "u_v6_4",
          zhSubtitleCite: "——《话・卷六　关于追求真理・怎样追求真理（四）》",
          zhBracketCite: "《话・卷六　关于追求真理・怎样追求真理（四）》",
          targetCite: "– La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (4)",
          targetBracketCite: "(La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (4)).",
        },
        {
          zhTitle: "传福音是所有信神之人义不容辞的本分",
          enTitle: "Preaching the Gospel Is the Duty All Believers Are Bound to Fulfill",
          targetTitle: "Prêcher l’Évangile est le devoir dont tous les croyants sont tenus de s’acquitter",
          docUrl: "u_v3_gospel",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・传福音是所有信神之人义不容辞的本分》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・传福音是所有信神之人义不容辞的本分》",
          targetCite: "– La Parole, vol. 3 : Discours de Christ des derniers jours, Prêcher l’Évangile est le devoir dont tous les croyants sont tenus de s’acquitter",
          targetBracketCite: "(La Parole, vol. 3 : Discours de Christ des derniers jours, Prêcher l’Évangile est le devoir dont tous les croyants sont tenus de s’acquitter).",
        },
      ],
      articleDocsCache: new Map([
        ["u_v6_19", [fullR4]],
        ["u_v3_p3", [fullR6]],
        ["u_v6_4", [fullR7Q1]],
        ["u_v3_gospel", [fullR7Q2, fullR8]],
      ]),
    };

    const result = runTrilingualUpdate({
      mode: "scripture_only",
      langName: "法语",
      rule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: baseDocx,
      catalog,
    });

    const roundDocx = await parseRichDocx(await exportWorkflowResultToDocx(result));
    for (let i = 0; i < finDocx.rows.length; i += 1) {
      expect(roundDocx.rows[i].cells[2].text).toBe(finDocx.rows[i].cells[2].text);
    }
  });

  it("matches human reference 对比最终稿 across all 11 rows of French sample 67 in dialogue_and_scripture mode", async () => {
    const dir = path.join(SAMPLES_ROOT, "2三语更新", "更新三语台词和神话和摘自：");
    const oldDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "旧稿-中英法_67_追求金钱名利能给人带来什么_20261108.docx"))),
    );
    const baseDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "中英底稿-中英X_台前六_67_追求金钱名利能给人带来什么_20250523.docx"))),
    );
    const finDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "对比最终稿-中英法_67_追求金钱名利能给人带来什么_20250124.docx"))),
    );
    const xlsxBytes = new Uint8Array(
      fs.readFileSync(path.join(dir, "剧本-10-法语-562《追求金钱名利能给人带来什么》20250228.xlsx")),
    );
    const sheets = await readXlsxAllSheets(xlsxBytes);
    const targetSheet = sheets.find((s) => /书稿分行稿|分行稿|定稿|final/i.test(s.name)) ?? sheets[0];
    const newScript = gridToScriptDocument(targetSheet.name, targetSheet.rows);
    const rule = resolvePunctuationRule("法语");

    const catalog: LanguageCatalog = {
      langName: "法语",
      rule,
      godSaysText: "Dieu Tout-Puissant dit :",
      commonFixedTerms: new Map(),
      citations: [],
      hymns: [],
      bibleEntries: [
        {
          chapterRef: "马太福音 16:26 / Matthew 16:26",
          chinese: finDocx.rows[7].cells[0].text.slice(0, 30),
          english: "For what is a man profited, if he shall gain the whole world, and lose his own soul? or what shall a man give in exchange for his soul?",
          targetText: "Et que servirait-il à un homme de gagner tout le monde, s’il perdait son âme ? ou, que donnerait un homme en échange de son âme ?",
        },
      ],
      idioms: [],
      lordsPrayer: [],
      rosterEntries: [],
      articles: [],
      articleDocsCache: new Map(),
    };

    const result = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      langName: "法语",
      rule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: baseDocx,
      newScriptDoc: newScript,
      catalog,
    });

    const roundDocx = await parseRichDocx(await exportWorkflowResultToDocx(result));
    for (let i = 0; i < finDocx.rows.length; i += 1) {
      expect(roundDocx.rows[i].cells[2].text).toBe(finDocx.rows[i].cells[2].text);
      expect(roundDocx.rows[i].cells[0].text).toBe(finDocx.rows[i].cells[0].text);
      expect(roundDocx.rows[i].cells[1].text).toBe(finDocx.rows[i].cells[1].text);
    }
  });
});
