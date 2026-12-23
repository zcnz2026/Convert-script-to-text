import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import {
  collectQuotedPassagesFromDocxRows,
  precomputeAiExcerptsIntoCatalog,
} from "../src/ai/excerpt-extractor";
import type { ArticleParagraph, LanguageCatalog } from "../src/catalog/catalog-types";
import { CONFIG_TEMPLATE_SHEET_NAMES, parseCloudConfigSheets } from "../src/catalog/config-template";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { extractStyledSegmentsFromRow, parseRichDocx, type DocxRun, type RichDocxDocument } from "../src/docx/docx-model";
import { buildUpdatedDocx } from "../src/docx/docx-writer";
import { packZipEntries } from "../src/docx/zip-codec";
import { gridToScriptDocument, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { parseDocxDocumentXml } from "../src/google/docx-drive-client";
import { exportWorkflowResultToDocx, lookupGodWordsInCatalog } from "../src/workflows/shared-helpers";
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

  it("rejects decoy paragraphs sharing tail phrases when draft head wording was revised and crops head/tail accurately", () => {
    const rule = resolvePunctuationRule("法语");
    const decoyPara: ArticleParagraph = {
      chinese:
        "也有一些人离开的原因和多数被淘汰的人一样，他们不追求真理，不能顺服神的主宰安排，因着神的权柄、因着神的公义性情，也因着神的主宰安排而改变、而决定。你们说是不是这样？（是。）",
      english:
        "There are also some people who leave for the same reason as the majority of those who are eliminated; they do not submit to God’s sovereignty and arrangements, changing and being decided because of God’s authority, God’s righteous disposition, and God’s sovereignty and arrangements. Is this not true? (Yes.)",
      target:
        "Il y a aussi des gens qui partent pour la même raison que la majorité de ceux qui sont éliminés ; ils ne se soumettent pas à la souveraineté et aux arrangements de Dieu, changeant et étant décidés en raison de l’autorité de Dieu, du tempérament juste de Dieu, ainsi que de la souveraineté et des arrangements de Dieu. N’est-ce pas vrai ? (Si.) " +
        "Texte non cité très long. ".repeat(80),
    };
    const realPara: ArticleParagraph = {
      chinese:
        "前面交通了怎样对待病痛。人临到疾病时应当顺服神的摆布。还有一点要补充，就是死亡这个事与人生中其他任何一件大事在性质上是一样的，都不由得人选择，更不是以人的意志为转移的，都是在造物主的命定、主宰之下的。如果一个人求死，那不一定死，求生，也不一定活，这一切都在神的主宰、命定之下，因着神的权柄、因着神的公义性情，也因着神的主宰安排而改变、而决定。所以人应当顺服造物主的安排。",
      english:
        "Earlier we fellowshipped on illness. People ought to submit when facing sickness. There is something else to note, and that is that the matter of death is the same in nature as any other major event in life; none of them are up to people to choose, much less are they subject to human will—all are under the Creator’s ordination and sovereignty. If a person seeks death, they may not die; if they seek to live, they may not live. All of this is under God’s sovereignty and ordination, and it changes and is decided because of God’s authority, because of God’s righteous disposition, and because of God’s sovereignty and arrangements. Therefore, people ought to submit to the Creator’s arrangements.",
      target:
        "Plus tôt, nous avons échangé sur la maladie. Les gens doivent se soumettre face à la maladie. Il y a un autre point à ajouter : la question de la mort est de la même nature que tout autre événement majeur de la vie ; aucun d’entre eux ne dépend du choix de l’homme, et encore moins de sa volonté, tout est sous la prédestination et la souveraineté du Créateur. Si une personne cherche la mort, elle ne mourra pas nécessairement ; si elle cherche à vivre, elle ne vivra pas nécessairement. Tout cela est sous la souveraineté et la prédestination de Dieu, et cela change et se décide en raison de l’autorité de Dieu, du tempérament juste de Dieu, ainsi que de la souveraineté et des arrangements de Dieu. Par conséquent, les gens doivent se soumettre aux arrangements du Créateur.",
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
          zhTitle: "怎样追求真理（四）",
          enTitle: "How to Pursue the Truth (4)",
          targetTitle: "Comment poursuivre la vérité (4)",
          docUrl: "u_v6_4",
          zhSubtitleCite: "——《话・卷六　关于追求真理・怎样追求真理（四）》",
          zhBracketCite: "《话・卷六　关于追求真理・怎样追求真理（四）》",
          targetCite: "– La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (4)",
          targetBracketCite: "(La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (4)).",
        },
      ],
      articleDocsCache: new Map([["u_v6_4", [decoyPara, realPara]]]),
    };

    // Old draft wording: "死这个事与其他的事情在性质上应该是一样的..." / "The matter of death has the same nature as other matters..."
    const res = lookupGodWordsInCatalog(
      "死这个事与其他的事情在性质上应该是一样的，都不由得人选择，更不是以人的意志为转移的，它与人生当中其他的任何一件大事都是一样的，都是在造物主的命定、主宰之下的。如果一个人求死，那不一定死，求生，也不一定活，这一切都在神的主宰、命定之下，因着神的权柄、因着神的公义性情，也因着神的主宰安排而改变、而决定。",
      "The matter of death has the same nature as other matters; none of them are up to people to choose, much less are they subject to human will. Like any other major event in life, it is under the Creator’s ordination and sovereignty. If a person seeks death, they may not die; if they seek to live, they may not live. All of this is under God’s sovereignty and ordination, and it changes and is decided because of God’s authority, because of God’s righteous disposition, and because of God’s sovereignty and arrangements.",
      catalog,
      rule,
      [],
      "《话・卷六　关于追求真理・怎样追求真理（四）》",
    );

    expect(res.found).toBe(true);
    expect(res.targetText).not.toContain("Il y a aussi des gens qui partent");
    expect(res.targetText).not.toContain("Plus tôt, nous avons échangé");
    expect(res.targetText).not.toContain("Il y a un autre point à ajouter");
    expect(res.targetText).not.toContain("Par conséquent, les gens doivent");
    expect(res.targetText.startsWith("La question de la mort est de la même nature")).toBe(true);
    expect(res.targetText.endsWith("la souveraineté et des arrangements de Dieu.")).toBe(true);
  });

  it("recovers multi-paragraph …… quotes when AI returns a truncated 1-sentence fragment and skips inline book titles", async () => {
    const rule = resolvePunctuationRule("法语");
    const row = (
      await makeSynthetic3ColDocx([
        {
          c0: [{ text: "测试标题", bold: true, szHalfPt: 28 }],
          c1: [{ text: "Test Title", bold: true, szHalfPt: 28 }],
          c2: [{ text: "Titre test", bold: true, szHalfPt: 28 }],
        },
        {
          c0: [
            { text: "我想到", szHalfPt: 24 },
            { text: "《你到底是忠于谁的人呢？》", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: "里神的话：", szHalfPt: 24 },
            {
              text: "“现在在你们每个人面前放一些钱财，让你们自由选择，那你们多数人都会选择钱财而放弃真理。家庭与神、富足与贫穷的斗争中你们选择了什么，想必你们不会不知道吧！多年的心血换来的竟会是你们对我的放弃，而我对你们的期望却是与日俱增。若是让你们重新选择一次，你们又会是怎样的态度呢？此时，你们正在选择什么呢？……我也希望将你们的过去都一一忘掉，更希望看到你们今天的选择。因此，我还是劳驾你们再选择一次，看看你们到底是忠于谁的人呢？”",
              color: "0000FF",
              bold: true,
              szHalfPt: 24,
            },
            { text: "《话・卷一　神的显现与作工・你到底是忠于谁的人呢？》", color: "0000FF", szHalfPt: 21 },
          ],
          c1: [
            { text: "I recalled ", szHalfPt: 24 },
            { text: "“To Whom Exactly Are You Loyal?”", color: "0000FF", bold: true, szHalfPt: 24 },
            { text: " where God says: ", szHalfPt: 24 },
            {
              text: "“Were some money placed before each of you right now for you to choose freely, most of you would choose money and forsake the truth. Between family and God, riches and poverty, surely you are not ignorant of what you chose! Years of painstaking effort have been met with your abandonment of Me, whereas My expectations for you grow with each passing day. If you were allowed to choose once again, what would your attitude be? Right now, what are you choosing? … I, too, hope to forget everything in your past, and hope even more to see your choice today. Therefore, I must trouble you to choose once more: Let us see who it really is that you are loyal to.”",
              color: "0000FF",
              bold: true,
              szHalfPt: 24,
            },
            { text: " (The Word, Vol. 1. The Appearance and Work of God. To Whom Exactly Are You Loyal?)", color: "0000FF", szHalfPt: 21 },
          ],
          c2: [{ text: "Ancien texte", szHalfPt: 24 }],
        },
      ])
    ).rows;

    const collected = collectQuotedPassagesFromDocxRows(row);
    expect(collected).toHaveLength(1);
    expect(collected[0].citationHint).toContain("你到底是忠于谁的人呢？");

    // Split Part 1 across 2 paragraphs (80% in Para A, 20% + unquoted trailing sentence in Para B) + Part 2 in Para D with "I also hope" wording
    const paras: ArticleParagraph[] = [
      {
        chinese:
          "现在在你们每个人面前放一些钱财，让你们自由选择，那你们多数人都会选择钱财而放弃真理。家庭与神、富足与贫穷的斗争中你们选择了什么，想必你们不会不知道吧！多年的心血换来的竟会是你们对我的放弃，而我对你们的期望却是与日俱增。",
        english:
          "Were some money placed before each of you right now for you to choose freely, most of you would choose money and forsake the truth. Between family and God, riches and poverty, surely you are not ignorant of what you chose! Years of painstaking effort have been met with your abandonment of Me, whereas My expectations for you grow with each passing day.",
        target:
          "Si on plaçait maintenant de l’argent devant chacun de vous pour choisir librement, la plupart d’entre vous choisiraient l’argent et abandonneraient la vérité. Entre la famille et Dieu, la richesse et la pauvreté, vous n’ignorez sûrement pas ce que vous avez choisi ! Des années d’efforts minutieux ont été récompensées par votre abandon de Moi, tandis que Mes attentes envers vous grandissent chaque jour.",
      },
      {
        chinese: "若是让你们重新选择一次，你们又会是怎样的态度呢？此时，你们正在选择什么呢？这是紧跟在后面但未引用的一句神的话。",
        english: "If you were allowed to choose once again, what would your attitude be? Right now, what are you choosing? This is an unquoted trailing sentence.",
        target: "Si on vous permettait de choisir à nouveau, quelle serait votre attitude ? En ce moment, que choisissez-vous ? Ceci est une phrase finale non citée.",
      },
      {
        chinese: "中间完全未引用的过渡段。",
        english: "Completely unquoted middle paragraph.",
        target: "Paragraphe intermédiaire entièrement non cité.",
      },
      {
        chinese: "前面未引用的句子。我也希望将你们的过去都一一忘掉，更希望看到你们今天的选择。因此，我还是劳驾你们再选择一次，看看你们到底是忠于谁的人呢？后面未引用的句子。",
        english:
          "Preceding unquoted sentence. I also hope to forget every part of your past, and hope even more to see your choice today. Therefore, I must trouble you to choose once more: Let us see who it really is that you are loyal to. Trailing unquoted sentence.",
        target:
          "Phrase précédente non citée. J’espère également oublier chaque partie de votre passé et j’espère encore plus voir votre choix aujourd’hui. Par conséquent, Je dois vous demander de prendre la peine de choisir une nouvelle fois : envers qui, exactement, êtes-vous loyaux ? Phrase finale non citée.",
      },
    ];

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
          zhTitle: "你到底是忠于谁的人呢？",
          enTitle: "To Whom Exactly Are You Loyal?",
          targetTitle: "À qui es-tu loyal, exactement ?",
          docUrl: "u_loyal",
          zhSubtitleCite: "——《话・卷一　神的显现与作工・你到底是忠于谁的人呢？》",
          zhBracketCite: "《话・卷一　神的显现与作工・你到底是忠于谁的人呢？》",
          targetCite: "– La Parole, vol. 1 : L’apparition et l’œuvre de Dieu, À qui es-tu loyal, exactement ?",
          targetBracketCite: "(La Parole, vol. 1 : L’apparition et l’œuvre de Dieu, À qui es-tu loyal, exactement ?).",
        },
      ],
      articleDocsCache: new Map([["u_loyal", paras]]),
    };

    // Simulate bad Gemini flash-lite response returning only a 60-char fragment for a 430-char part
    await precomputeAiExcerptsIntoCatalog(collected, catalog, rule, {
      enabled: true,
      hasKeys: true,
      model: "gemini-3.5-flash-lite",
      runner: async <T>() =>
        ({
          items: [
            { id: "q_1", segments: ["En ce moment, que choisissez-vous ?"] },
            { id: "q_2", segments: ["envers qui, exactement, êtes-vous loyaux ?"] },
          ],
        }) as unknown as T,
    });

    const hit = lookupGodWordsInCatalog(collected[0].zh, collected[0].en, catalog, rule, [], collected[0].citationHint);
    expect(hit.found).toBe(true);
    expect(hit.targetText).toContain("Si on plaçait maintenant de l’argent");
    expect(hit.targetText).toContain("En ce moment, que choisissez-vous ? […] J’espère également oublier");
    expect(hit.targetText).not.toContain("non citée");
  });

  it("auto-upgrades legacy v0.0.1 French cloud punctuation config, preserves spaces around straight inner quotes, and parses 4-col indexed manuscripts", () => {
    const legacyRuleRows = [
      [
        "语系", "识别别名", "左双引号", "右双引号", "内层左单引号", "内层右单引号",
        "三级引号左", "三级引号右", "撇号", "剧本省略号", "逗号在引号内", "句号位置",
        "句号+引号位置", "问号、感叹号+引号句号位置", "圣经摘自句点", "仅单排通用摘自", "句末句号(无填无)",
      ],
      [
        "法语", "法语、法文", "« ", " »", '"', '"',
        "‘", "’", "'", "[…]", "否", "引号外",
        "", "", "同英文", "否", ".",
      ],
    ];
    const parsedCloud = parseCloudConfigSheets(
      new Map([[CONFIG_TEMPLATE_SHEET_NAMES.rules, legacyRuleRows.map((r) => r.map((text) => ({ text })))]]),
    );
    const frRule = resolvePunctuationRule("法语", parsedCloud.rules);
    expect(frRule.singleOpen).toBe("“");
    expect(frRule.singleClose).toBe("”");
    expect(frRule.apostrophe).toBe("’");
    expect(frRule.periodMode).toBe("sentence_inside_phrase_outside");

    const xml4Col =
      `<w:document><w:body><w:tbl>` +
      `<w:tr><w:tc><w:p><w:r><w:t>序号</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>中文</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>英文</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>法文</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>在人看，“真可怜！”但在神看你的“去”是好事。</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>To people, “How pitiful!” Yet to God your “departure” is good.</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>L'homme dit : "Comme c'est pitoyable !" Mais pour Dieu ton "départ" est bon.</w:t></w:r></w:p></w:tc></w:tr>` +
      `</w:tbl></w:body></w:document>`;
    const paras = parseDocxDocumentXml(xml4Col, 1, 2, 3);
    expect(paras).toHaveLength(1);
    expect(paras[0].chinese).toContain("在人看");
    expect(paras[0].target).toContain("pitoyable");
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
      updateBible: true,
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

describe("Trilingual Update 3-column canonical sync & intra-sentence semicolon ellipsis (synthetic CI)", () => {
  it("synchronizes Col 0 (ZH), Col 1 (EN), and Col 2 (FR) God's words + citations, preserves quote-introducing colons, updates dialogue after back-to-back quotes, and crops ; […] accurately", async () => {
    const frRule = resolvePunctuationRule("法语");
    const oldDocx = await makeSynthetic3ColDocx([
      {
        c0: [{ text: "4　如何放手让儿女学会独立", color: "0000FF", bold: true }],
        c1: [{ text: "4. How to Let Go", color: "0000FF", bold: true }],
        c2: [{ text: "4. Comment lâcher prise", color: "0000FF", bold: true }],
      },
      {
        c0: [
          { text: "后来，我看到神的话：" },
          { text: "“", color: "0000FF" },
          { text: "你经历的苦难他们也要经历，你经历的人生他们也要经历，……你想帮助他们免去一切的苦难，享受到全天下所有的福分，这是痴心妄想，是愚蠢的想法。", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷六　关于追求真理・怎样追求真理（十九）》", color: "0000FF", szHalfPt: 21 },
          { text: "“", color: "0000FF" },
          { text: "父母对子女只是尽到旧版责任。", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》", color: "0000FF", szHalfPt: 21 },
          { text: "神说父母只是在孩子未成年期间尽到责任。" },
        ],
        c1: [
          { text: "Later, I read God’s words: " },
          { text: "“", color: "0000FF" },
          { text: "The suffering you experience, they must also experience; the life you live, they must also live; … wanting to help them avoid all suffering and enjoy all the blessings in the world is a silly delusion and a foolish idea", color: "0000FF", bold: true },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 6. On the Pursuit of the Truth. How to Pursue the Truth (19))", color: "0000FF", szHalfPt: 21 },
          { text: ". “", color: "0000FF" },
          { text: "Parents only fulfill their old draft duty toward children", color: "0000FF", bold: true },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 3. The Discourses of Christ of the Last Days. Only by Recognizing One’s Own Misguided Views Can One Truly Transform)", color: "0000FF", szHalfPt: 21 },
          { text: ". God says parents only fulfill their duty while children are minors." },
        ],
        c2: [
          { text: "Plus tard, j’ai lu les paroles de Dieu : " },
          { text: "« ", color: "0000FF" },
          { text: "Ancien texte français non mis à jour", color: "0000FF", bold: true },
          { text: " » ", color: "0000FF" },
          { text: "(La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (19)). ", color: "0000FF", szHalfPt: 21 },
          { text: "« ", color: "0000FF" },
          { text: "Ancien deuxième extrait", color: "0000FF", bold: true },
          { text: " » ", color: "0000FF" },
          { text: "(La Parole, vol. 3 : Discours de Christ des derniers jours, Seule la reconnaissance de ses propres opinions erronées permet de vraiment se transformer).", color: "0000FF", szHalfPt: 21 },
          { text: " Dieu dit que les parents remplissent seulement leur devoir tant que les enfants sont mineurs." },
        ],
      },
    ]);

    const newScript = gridToScriptDocument("Script", [
      ["Line", "Character", "Chinese", "English", "French", "筛选列"],
      ["0", "标题", "如何放手让儿女学会独立", "How to Let Go", "Comment lâcher prise", "标题"],
      ["1", "旁白", "后来，我看到神的话。", "Later, I read God's words.", "Plus tard, j'ai lu les paroles de Dieu.", ""],
      ["2", "朗诵", "“你经历的苦难他们也要经历，", '"The suffering you experience,', "", "卷六　关于追求真理・怎样追求真理（十九）"],
      ["3", "朗诵", "父母对子女只是尽到新版抚养义务。”", 'Parents only fulfill their updated nurturing obligation toward children."', "", "卷三　末世基督座谈纪要"],
      ["4", "旁白", "神说父母只是在孩子未成年期间尽到抚养义务。", "God says parents only fulfill their obligation while children are minors.", "Dieu dit que les parents remplissent seulement leur obligation tant que les enfants sont mineurs.", ""],
    ]);

    const catalog: LanguageCatalog = {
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
          zhTitle: "怎样追求真理（十九）",
          enTitle: "How to Pursue the Truth (19)",
          targetTitle: "Comment poursuivre la vérité (19)",
          docUrl: "doc://vol6_19",
          zhSubtitleCite: "——《话・卷六　关于追求真理・怎样追求真理（十九）》",
          zhBracketCite: "《话・卷六　关于追求真理・怎样追求真理（十九）》",
          targetCite: "– La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (19)",
          targetBracketCite: "(La Parole, vol. 6 : Sur la poursuite de la vérité, Comment poursuivre la vérité (19)).",
        },
        {
          zhTitle: "认识自己的错误观点才能有真实转变",
          enTitle: "Only by Knowing One’s Own Wrong Views Can One Truly Transform",
          targetTitle: "Seule la connaissance de ses propres opinions erronées permet de vraiment se transformer",
          docUrl: "doc://vol3_views",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》",
          targetCite: "– La Parole, vol. 3 : Discours de Christ des derniers jours, Seule la connaissance de ses propres opinions erronées permet de vraiment se transformer",
          targetBracketCite: "(La Parole, vol. 3 : Discours de Christ des derniers jours, Seule la connaissance de ses propres opinions erronées permet de vraiment se transformer).",
        },
      ],
      articleDocsCache: new Map([
        [
          "doc://vol6_19",
          [
            {
              chinese: "你经历的苦难他们也要经历，你经历的人生他们也要经历，你经历的抚养未成年子女的过程他们也要经历，你想帮助他们免去一切的苦难享受到全天下所有的福分，这是痴心妄想，是愚蠢的想法。",
              english: "The suffering you experience, they will also experience; the life you go through, they will also go through; the process you have gone through of raising minor children, they will also go through; wanting to help them avoid all suffering and enjoy all the blessings in the world is wishful thinking and a foolish idea.",
              target: "Les souffrances que tu traverses, ils les traverseront aussi ; la vie que tu traverses, ils la traverseront aussi ; le processus par lequel tu es passé pour élever des enfants mineurs, ils le traverseront aussi ; vouloir les aider à éviter toute souffrance et à profiter de toutes les bénédictions du monde, c’est prendre ses désirs pour des réalités et c’est une idée stupide.",
            },
          ],
        ],
        [
          "doc://vol3_views",
          [
            {
              chinese: "父母对子女只是尽到新版抚养义务。",
              english: "Parents aren't their children's slaves and only fulfill their updated nurturing obligation toward children.",
              target: "Les parents ne sont pas les esclaves de leurs enfants et remplissent seulement leur obligation mise à jour envers eux.",
            },
          ],
        ],
      ]),
    };

    const res = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      langName: "法语",
      rule: frRule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: oldDocx,
      newScriptDoc: newScript,
      catalog,
    });

    const row = res.rows[1];
    // 1. Quote-introducing colon preserved (`:`, ` :`, `：`) instead of subtitle period
    expect(row.chineseAfter).toContain("后来，我看到神的话：“");
    expect(row.englishAfter).toContain("Later, I read God’s words: “");
    expect(row.targetAfter).toContain("Plus tard, j’ai lu les paroles de Dieu : « ");

    // 2. Intra-sentence semicolon + […] cropped & synced across ALL 3 columns
    expect(row.chineseAfter).toContain("你经历的苦难他们也要经历，你经历的人生他们也要经历，……你想帮助他们免去一切的苦难享受到全天下所有的福分");
    expect(row.englishAfter).toContain("they will also go through; … wanting to help them avoid all suffering");
    expect(row.targetAfter).toContain("ils la traverseront aussi ; […] vouloir les aider à éviter toute souffrance");

    // 3. Second back-to-back quote + updated English/French citation + curly apostrophes + trailing dialogue update (`obligation`)
    expect(row.englishAfter).toContain("Parents aren’t their children’s slaves");
    expect(row.englishAfter).toContain("Only by Knowing One’s Own Wrong Views Can One Truly Transform)");
    expect(row.englishAfter).toContain("God says parents only fulfill their obligation while children are minors.");
    expect(row.chineseAfter).toContain("神说父母只是在孩子未成年期间尽到抚养义务。");
    expect(row.targetAfter).toContain("Seule la connaissance de ses propres opinions erronées");
    expect(row.targetAfter).toContain("remplissent seulement leur obligation tant que les enfants sont mineurs.");

    // 4. columnScope === "target_only": 3-column doc updates ONLY Col 2 Foreign Target while keeping BOTH Col 0 Chinese & Col 1 English strictly untouched!
    const targetOnlyRes = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      columnScope: "target_only",
      langName: "法语",
      rule: frRule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: oldDocx,
      newScriptDoc: newScript,
      catalog,
    });
    expect(targetOnlyRes.rows[1].chineseAfter).toBeUndefined();
    expect(targetOnlyRes.rows[1].englishAfter).toBeUndefined();
    expect(targetOnlyRes.rows[1].targetAfter).toContain("Seule la connaissance de ses propres opinions erronées");
    expect(targetOnlyRes.rows[1].targetAfter).toContain("remplissent seulement leur obligation tant que les enfants sont mineurs.");
    const targetOnlyDocx = await parseRichDocx(await exportWorkflowResultToDocx(targetOnlyRes));
    expect(targetOnlyDocx.tableColumnCount).toBe(3);
    expect(targetOnlyDocx.rows[1].cells[0].text).toBe(oldDocx.rows[1].cells[0].text);
    expect(targetOnlyDocx.rows[1].cells[1].text).toBe(oldDocx.rows[1].cells[1].text);
    expect(targetOnlyDocx.rows[1].cells[2].text).toContain("Seule la connaissance de ses propres opinions erronées");
  });

  it("supports 2-column 中英 single-file updates in both en_only (lock Chinese, update English) and zh_en (update both Chinese & English) scopes and exports 2-column Word", async () => {
    const enc = new TextEncoder();
    const make2ColDocx = async (rowsSpec: Array<{ c0: DocxRun[]; c1: DocxRun[] }>): Promise<RichDocxDocument> => {
      const xml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:body><w:tbl><w:tblGrid><w:gridCol w:w="7200"/><w:gridCol w:w="7200"/></w:tblGrid>` +
        rowsSpec
          .map(() => `<w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>`)
          .join("") +
        `</w:tbl></w:body></w:document>`;
      const empty = await parseRichDocx(
        await packZipEntries(
          new Map([
            ["word/document.xml", enc.encode(xml)],
            ["[Content_Types].xml", enc.encode(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`)],
            ["word/_rels/document.xml.rels", enc.encode(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`)],
          ]),
          true,
        ),
      );
      return parseRichDocx(
        await buildUpdatedDocx(
          empty,
          rowsSpec.map((r, rowIndex) => ({ rowIndex, col0: { runs: r.c0 }, col1: { runs: r.c1 } })),
          [],
          { expandTo3Columns: false },
        ),
      );
    };

    const old2ColDocx = await make2ColDocx([
      {
        c0: [{ text: "4　如何放手让儿女学会独立", color: "0000FF", bold: true }],
        c1: [{ text: "4. How to Let Go", color: "0000FF", bold: true }],
      },
      {
        c0: [
          { text: "后来，我看到神的话：" },
          { text: "“", color: "0000FF" },
          { text: "父母对子女只是尽到旧版责任。", color: "0000FF", bold: true },
          { text: "”", color: "0000FF" },
          { text: "《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》", color: "0000FF", szHalfPt: 21 },
          { text: "神说父母只是在孩子未成年期间尽到责任。" },
        ],
        c1: [
          { text: "Later, I read God’s words: " },
          { text: "“", color: "0000FF" },
          { text: "Parents only fulfill their old draft duty toward children", color: "0000FF", bold: true },
          { text: "” ", color: "0000FF" },
          { text: "(The Word, Vol. 3. The Discourses of Christ of the Last Days. Only by Recognizing One’s Own Misguided Views Can One Truly Transform)", color: "0000FF", szHalfPt: 21 },
          { text: ". God says parents only fulfill their duty while children are minors." },
        ],
      },
    ]);
    expect(old2ColDocx.tableColumnCount).toBe(2);

    // Verify 2-column English single-article Google Doc XML parsing (`中文 | 英文`)
    const enSingleDocXml =
      `<w:document><w:body><w:tbl>` +
      `<w:tr><w:tc><w:p><w:r><w:t>前面未引用句。父母对子女只是尽到新版抚养义务。后面未引用句。</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Preceding unquoted sentence. Parents aren't their children's slaves and only fulfill their updated nurturing obligation toward children. Trailing unquoted sentence.</w:t></w:r></w:p></w:tc></w:tr>` +
      `</w:tbl></w:body></w:document>`;
    const enParas = parseDocxDocumentXml(enSingleDocXml, 1, 2, 2);
    expect(enParas.length).toBe(1);
    expect(enParas[0].english).toContain("Parents aren't");
    expect(enParas[0].target).toContain("Parents aren't");

    const enRule = resolvePunctuationRule("英文");
    const enCatalog: LanguageCatalog = {
      langName: "英文",
      rule: enRule,
      godSaysText: "Almighty God says:",
      commonFixedTerms: new Map(),
      citations: [],
      hymns: [],
      bibleEntries: [],
      idioms: [],
      lordsPrayer: [],
      rosterEntries: [],
      articles: [
        {
          zhTitle: "认识自己的错误观点才能有真实转变",
          enTitle: "Only by Knowing One’s Own Wrong Views Can One Truly Transform",
          targetTitle: "Only by Knowing One’s Own Wrong Views Can One Truly Transform",
          docUrl: "doc://en_views",
          zhSubtitleCite: "——《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》",
          zhBracketCite: "《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》",
          targetCite: "—The Word, Vol. 3. The Discourses of Christ of the Last Days. Only by Knowing One’s Own Wrong Views Can One Truly Transform",
          targetBracketCite: "(The Word, Vol. 3. The Discourses of Christ of the Last Days. Only by Knowing One’s Own Wrong Views Can One Truly Transform).",
        },
      ],
      articleDocsCache: new Map([["doc://en_views", enParas]]),
    };

    // 2-language English script (no 3rd foreign column; Note is col 4)
    const enScript = gridToScriptDocument("EnScript", [
      ["Line", "Character", "Chinese", "English", "Note", "筛选列"],
      ["0", "标题", "如何放手让儿女学会独立", "How to Let Go", "Writer is female", "标题"],
      ["1", "旁白", "后来，我看到神的话。", "Later, I read God's words.", "", ""],
      ["2", "朗诵", "“父母对子女只是尽到新版抚养义务。”", '"Parents aren\'t their children\'s slaves and only fulfill their updated nurturing obligation toward children."', "", "卷三　末世基督座谈纪要"],
      ["3", "旁白", "神说父母只是在孩子未成年期间尽到抚养义务。", "God says parents' role is only to fulfill their obligation while children are minors.", "", ""],
    ]);

    // Case A: columnScope === "en_only" (only 1 file uploaded, Chinese untouched, ONLY English updated, 2-col export)
    const enOnlyRes = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      columnScope: "en_only",
      langName: "英文",
      rule: enRule,
      oldTrilingualDocx: old2ColDocx,
      newScriptDoc: enScript,
      catalog: enCatalog,
    });
    expect(enOnlyRes.keepTwoColumns).toBe(true);
    expect(enOnlyRes.rows[1].chineseAfter).toBeUndefined();
    expect(enOnlyRes.rows[1].targetAfter).toBe(
      "Later, I read God’s words: “Parents aren’t their children’s slaves and only fulfill their updated nurturing obligation toward children” (The Word, Vol. 3. The Discourses of Christ of the Last Days. Only by Knowing One’s Own Wrong Views Can One Truly Transform). God says parents’ role is only to fulfill their obligation while children are minors.",
    );
    const enOnlyOut = await parseRichDocx(await exportWorkflowResultToDocx(enOnlyRes));
    expect(enOnlyOut.tableColumnCount).toBe(2);
    expect(enOnlyOut.rows[1].cells[0].text).toBe(old2ColDocx.rows[1].cells[0].text);
    expect(enOnlyOut.rows[1].cells[1].text).toBe(enOnlyRes.rows[1].targetAfter);

    // Case B: columnScope === "zh_en" (only 1 file uploaded, BOTH Chinese & English updated, 2-col export)
    const zhEnRes = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      columnScope: "zh_en",
      langName: "英文",
      rule: enRule,
      oldTrilingualDocx: old2ColDocx,
      newScriptDoc: enScript,
      catalog: enCatalog,
    });
    expect(zhEnRes.keepTwoColumns).toBe(true);
    expect(zhEnRes.rows[1].chineseAfter).toBe(
      "后来，我看到神的话：“父母对子女只是尽到新版抚养义务。”《话・卷三　末世基督座谈纪要・认识自己的错误观点才能有真实转变》神说父母只是在孩子未成年期间尽到抚养义务。",
    );
    const zhEnOut = await parseRichDocx(await exportWorkflowResultToDocx(zhEnRes));
    expect(zhEnOut.tableColumnCount).toBe(2);
    expect(zhEnOut.rows[1].cells[0].text).toBe(zhEnRes.rows[1].chineseAfter);
    expect(zhEnOut.rows[1].cells[1].text).toBe(enOnlyRes.rows[1].targetAfter);
  });
});
