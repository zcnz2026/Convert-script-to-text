import fs from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { resolvePunctuationRule } from "../src/catalog/lang-presets";
import { parseRichDocx } from "../src/docx/docx-model";
import { gridToScriptDocument, readXlsxAllSheets } from "../src/docx/script-table-reader";
import { runTrilingualUpdate } from "../src/workflows/trilingual-update";

const SAMPLES_ROOT = path.resolve(__dirname, "..", "..");

const HAS_TU_SAMPLES = fs.existsSync(path.join(SAMPLES_ROOT, "2三语更新"));

describe.runIf(HAS_TU_SAMPLES)("Workflow 2: 三语更新 (trilingual-update dual modes)", () => {
  it("runs scripture_only mode on French sample 18 without modifying black dialogue rows", async () => {
    const dir = path.join(SAMPLES_ROOT, "2三语更新", "只更新三语神话和摘自：");
    const oldDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "旧稿-中英法_18 在险境中坚守本分_20250130.docx"))),
    );
    const baseDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(path.join(dir, "中英底稿-中英X_台前五_18 在险境中坚守本分_20250529.docx")),
      ),
    );
    const rule = resolvePunctuationRule("法语");

    const result = runTrilingualUpdate({
      mode: "scripture_only",
      langName: "法语",
      rule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: baseDocx,
    });

    expect(result.modeLabel).toContain("仅更新三语神话和摘自");
    expect(result.stats.totalRows).toBe(oldDocx.rows.length);

    // Non-scripture dialogue rows must stay skipped and preserve exact old target text
    const skippedDialogues = result.rows.filter((r) => r.semantic === "dialogue" && r.status === "skipped");
    expect(skippedDialogues.length).toBeGreaterThan(0);
    for (const d of skippedDialogues) {
      expect(d.targetAfter).toBe(d.targetBefore);
    }

    // Blue scripture / citation rows must be detected for update or review, and surface editorial comments from 中英底稿
    const scriptureRows = result.rows.filter(
      (r) => r.semantic === "god_words" || r.semantic === "mixed_god_words" || r.semantic === "citation",
    );
    expect(scriptureRows.length).toBeGreaterThan(0);
    const hasBaseCommentHint = scriptureRows.some((r) => (r.comment || "").includes("中英底稿批注"));
    expect(hasBaseCommentHint).toBe(true);
  });

  it("runs dialogue_and_scripture mode on French sample 67 with new script xlsx and detects dialogue diffs", async () => {
    const dir = path.join(SAMPLES_ROOT, "2三语更新", "更新三语台词和神话和摘自：");
    const oldDocx = await parseRichDocx(
      new Uint8Array(fs.readFileSync(path.join(dir, "旧稿-中英法_67_追求金钱名利能给人带来什么_20261108.docx"))),
    );
    const baseDocx = await parseRichDocx(
      new Uint8Array(
        fs.readFileSync(path.join(dir, "中英底稿-中英X_台前六_67_追求金钱名利能给人带来什么_20250523.docx")),
      ),
    );
    const xlsxBytes = new Uint8Array(
      fs.readFileSync(path.join(dir, "剧本-10-法语-562《追求金钱名利能给人带来什么》20250228.xlsx")),
    );
    const sheets = await readXlsxAllSheets(xlsxBytes);
    const newScript = gridToScriptDocument(sheets[0].name, sheets[0].rows);
    const rule = resolvePunctuationRule("法语");

    const result = runTrilingualUpdate({
      mode: "dialogue_and_scripture",
      langName: "法语",
      rule,
      oldTrilingualDocx: oldDocx,
      zhEnBaseDocx: baseDocx,
      newScriptDoc: newScript,
    });

    expect(result.modeLabel).toContain("完整更新三语台词和神话和摘自");
    expect(result.stats.totalRows).toBe(oldDocx.rows.length);
    const matchedDialogue = result.rows.filter((r) => r.semantic === "dialogue" && r.status === "matched");
    expect(matchedDialogue.length).toBeGreaterThan(0);
  });
});
