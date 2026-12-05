import type {
  GoogleDocsClient,
  ManuscriptColumnOrder,
} from "../google/docs-client";
import type { GoogleSheetsClient } from "../google/sheets-client";
import { parseGoogleResourceUrl } from "../google/url-parser";
import { diagLog } from "../platform/diag-log";
import type { LanguageResourceLinks, PunctuationRule } from "../types/domain";
import {
  type CloudWorkspaceConfig,
  DEFAULT_LANG_SHEET_COLS,
  DEFAULT_SHARED_SHEETS_CONFIG,
  type PerLanguageSheetColumnConfig,
  type SharedSheetsConfig,
} from "../types/schema-config";
import type {
  ArticleParagraph,
  HymnEntry,
  LanguageCatalog,
  RichSheetGrid,
} from "./catalog-types";
import { parseCloudConfigSheets } from "./config-template";
import {
  extractSpeakerPrefixesFromSpecialGrid,
  parseDigitsLettersGrid,
  parsePerLangSpecialCitationsGrid,
  parseVol4ShortCitationsFromCatalogGrid,
} from "./master-tables-loader";
import {
  parseArticleCatalogSheet,
  parseBibleLibrarySheet,
  parseCommonTermsSheet,
  parseHymnCatalogIndexSheet,
  parseHymnCitationsSheet,
  parseHymnSheet,
  parseIdiomGlossarySheet,
  parseLordsPrayerSheet,
  parseRosterSheet,
  parseWordCitationsSheet,
} from "./sheet-parsers";

export interface BuildLanguageCatalogOptions {
  sharedSheets?: Partial<SharedSheetsConfig>;
  langCols?: Partial<PerLanguageSheetColumnConfig>;
  hymnEpisodeKeyword?: string;
  onProgress?: (done: number, total: number, detail: string) => void;
}

export class CloudCatalogLoader {
  private sheets: GoogleSheetsClient;
  private docs: GoogleDocsClient;
  private gridCache = new Map<string, RichSheetGrid>();
  private docCache = new Map<string, ArticleParagraph[]>();

  constructor(sheets: GoogleSheetsClient, docs: GoogleDocsClient) {
    this.sheets = sheets;
    this.docs = docs;
  }

  /**
   * Clears all in-memory sheet and document caches so the next run always pulls live cloud data.
   */
  clearCaches(): void {
    this.gridCache.clear();
    this.docCache.clear();
  }

  private async loadGridCached(
    rawUrl: string,
    overrideGidOrTitle?: number | string | null,
  ): Promise<RichSheetGrid> {
    const parsed = parseGoogleResourceUrl(rawUrl, "sheet");
    if (!parsed || parsed.kind !== "sheet") return [];
    const targetGid = overrideGidOrTitle ?? parsed.gid;
    const key = `${parsed.id}:${targetGid ?? "first"}`;
    const hit = this.gridCache.get(key);
    if (hit) return hit;

    const { grid } = await this.sheets.fetchRichGrid(parsed.id, targetGid);
    this.gridCache.set(key, grid);
    return grid;
  }

  private async loadBibleGridSafe(rawUrl: string): Promise<RichSheetGrid> {
    if (!rawUrl) return [];
    const parsed = parseGoogleResourceUrl(rawUrl, "sheet");
    if (!parsed || parsed.kind !== "sheet") return [];
    if (parsed.gid !== null) return this.loadGridCached(rawUrl);

    const meta = await this.sheets.getSpreadsheetMeta(parsed.id);
    const tab = meta.sheets.find((s) => {
      const t = s.title.toLowerCase();
      if (/天主教|catholic|目录|catalog|格式/.test(t)) return false;
      return /圣经|bible/.test(t);
    });
    return this.loadGridCached(rawUrl, tab ? tab.sheetId : null);
  }

  private async loadHymnGridWithEpisodeKeyword(
    rawUrl: string,
    episodeKeyword?: string,
  ): Promise<RichSheetGrid> {
    if (!rawUrl) return [];
    const parsed = parseGoogleResourceUrl(rawUrl, "sheet");
    if (!parsed || parsed.kind !== "sheet") return [];

    const kw = (episodeKeyword || "").trim().toLowerCase();
    if (kw) {
      const meta = await this.sheets.getSpreadsheetMeta(parsed.id);
      const exactMatch = meta.sheets.find((s) =>
        s.title.toLowerCase().includes(kw),
      );
      if (exactMatch) {
        return this.loadGridCached(rawUrl, exactMatch.sheetId);
      }
      const numMatch = /(\d+)\s*期/.exec(kw);
      if (numMatch) {
        const epNum = `${numMatch[1]}期`;
        const epTab = meta.sheets.find((s) => s.title.includes(epNum));
        if (epTab) {
          return this.loadGridCached(rawUrl, epTab.sheetId);
        }
      }
    }

    return this.loadGridCached(rawUrl);
  }

  async loadCloudWorkspaceConfig(
    spreadsheetUrlOrId: string,
  ): Promise<CloudWorkspaceConfig> {
    // Always start a fresh cloud configuration fetch without stale sheet caches
    this.clearCaches();
    const parsed = parseGoogleResourceUrl(spreadsheetUrlOrId, "sheet");
    if (!parsed || parsed.kind !== "sheet") {
      throw new Error("无效的云端总配置表 Google Sheet 链接或 ID");
    }

    const meta = await this.sheets.getSpreadsheetMeta(parsed.id);
    const sheetsByName = new Map<string, RichSheetGrid>();
    await Promise.all(
      meta.sheets.map(async (tab) => {
        const grid = await this.loadGridCached(spreadsheetUrlOrId, tab.sheetId);
        sheetsByName.set(tab.title, grid);
      }),
    );

    return parseCloudConfigSheets(sheetsByName);
  }

  async loadArticleManuscript(
    rawUrl: string,
    cols?:
      | ManuscriptColumnOrder
      | Partial<
          Pick<
            PerLanguageSheetColumnConfig,
            | "manuscriptZhColIndex"
            | "manuscriptEnColIndex"
            | "manuscriptTargetColIndex"
          >
        >,
  ): Promise<ArticleParagraph[]> {
    const parsed = parseGoogleResourceUrl(rawUrl, "doc");
    if (!parsed) return [];

    const order: ManuscriptColumnOrder =
      cols && "zhCol1Based" in cols
        ? cols
        : {
            zhCol1Based:
              cols?.manuscriptZhColIndex ??
              DEFAULT_LANG_SHEET_COLS.manuscriptZhColIndex,
            enCol1Based:
              cols?.manuscriptEnColIndex ??
              DEFAULT_LANG_SHEET_COLS.manuscriptEnColIndex,
            targetCol1Based:
              cols?.manuscriptTargetColIndex ??
              DEFAULT_LANG_SHEET_COLS.manuscriptTargetColIndex,
          };

    const cacheKey = `${parsed.kind}:${parsed.id}:${parsed.gid ?? ""}:${order.zhCol1Based},${order.enCol1Based},${order.targetCol1Based}`;
    const hit = this.docCache.get(cacheKey);
    if (hit) return hit;

    let paragraphs: ArticleParagraph[] = [];
    if (parsed.kind === "doc") {
      paragraphs = await this.docs.fetchArticleParagraphs(parsed.id, order);
    } else {
      const grid = await this.loadGridCached(rawUrl);
      const zIdx = Math.max(0, order.zhCol1Based - 1);
      const eIdx = Math.max(0, order.enCol1Based - 1);
      const tIdx = Math.max(0, order.targetCol1Based - 1);
      paragraphs = grid
        .filter((r) => (r[tIdx]?.text || r[eIdx]?.text || "").trim().length > 0)
        .map((r) => ({
          chinese: r[zIdx]?.text ?? "",
          english: r.length >= 3 ? (r[eIdx]?.text ?? "") : "",
          target:
            r.length >= 3 ? (r[tIdx]?.text ?? "") : (r[1]?.text ?? ""),
        }));
    }

    this.docCache.set(cacheKey, paragraphs);
    return paragraphs;
  }

  async buildLanguageCatalog(
    links: LanguageResourceLinks,
    rule: PunctuationRule,
    opts?: BuildLanguageCatalogOptions,
  ): Promise<LanguageCatalog> {
    // Always clear previous run caches so every catalog sync pulls live Google Sheets data
    this.clearCaches();

    let stepDone = 0;
    const stepTotal = 8;
    const tick = (detail: string) => {
      stepDone = Math.min(stepTotal, stepDone + 1);
      opts?.onProgress?.(stepDone, stepTotal, detail);
    };

    const sharedCfg: SharedSheetsConfig = {
      ...DEFAULT_SHARED_SHEETS_CONFIG,
      ...(opts?.sharedSheets ?? {}),
    };

    const commonUrl = links.commonTermsUrl || sharedCfg.commonTermsUrl;
    const wordCitUrl =
      links.extraCitationSheetUrl || sharedCfg.wordCitationsUrl;
    const hymnCitUrl = sharedCfg.hymnCitationsUrl;
    const prayerUrl = links.lordsPrayerUrl || sharedCfg.lordsPrayerUrl;
    const rosterUrl = links.rosterSheetUrl || sharedCfg.rosterUrl;

    // Inspect unified workbook (e.g. 《XX语整理书籍相关资料》) for companion tabs so single-workbook URLs work automatically
    let catalogTabGrid: RichSheetGrid = [];
    let specialCitGrid: RichSheetGrid = [];
    let digitsGrid: RichSheetGrid = [];
    let wordHymnGrid: RichSheetGrid = [];
    let churchHymnGrid: RichSheetGrid = [];
    let fallbackIdiomGrids: RichSheetGrid[] = [];
    let fallbackBibleGrid: RichSheetGrid = [];
    let onlineBibleGrid: RichSheetGrid = [];
    let catholicBibleGrid: RichSheetGrid = [];
    let fallbackHymnGrid: RichSheetGrid = [];

    if (links.articleCatalogUrl) {
      const parsedCat = parseGoogleResourceUrl(links.articleCatalogUrl, "sheet");
      if (parsedCat && parsedCat.kind === "sheet") {
        const meta = await this.sheets.getSpreadsheetMeta(parsedCat.id);
        const findTab = (re: RegExp, excl?: RegExp) =>
          meta.sheets.find((s) => re.test(s.title) && (!excl || !excl.test(s.title)));

        const gidTab =
          parsedCat.gid !== null ? meta.sheets.find((s) => s.sheetId === parsedCat.gid) : undefined;
        const namedCatTab = findTab(/摘自汇总|六本书|新摘自|话在肉身显现摘自/i, /每日/);
        const catTab =
          gidTab && !/^链接$|^说明$|^目录$|^索引$/i.test(gidTab.title.trim())
            ? gidTab
            : namedCatTab ?? gidTab ?? meta.sheets[0];
        const spTab = !links.specialCitationsUrl && !links.extraCitationSheetUrl
          ? findTab(/特殊摘自|其他摘自|常用摘自|摘自模板/i)
          : undefined;
        const digTab = !links.digitsSheetUrl ? findTab(/数字[、,，]?字母|数字/) : undefined;
        const wordHymTab = !links.wordHymnDirUrl ? findTab(/神话语?诗歌|word\s*hymn/i) : undefined;
        const churchHymTab = !links.churchHymnDirUrl ? findTab(/教会诗歌|跟随羔羊|church\s*hymn/i) : undefined;
        const idTabs = !links.idiomSheetUrl
          ? meta.sheets.filter((s) => /俗语|撒但毒素|成语/.test(s.title))
          : [];
        const bibTab = !links.bibleSheetUrl
          ? findTab(/基督教圣经|圣经经文|圣经库|^圣经$|bible/i, /目录|圣经网|库里没有|天主教|catholic/i)
          : undefined;
        const onBibTab = !links.onlineBibleBackupUrl ? findTab(/圣经网|库里没有|online\s*bible/i) : undefined;
        const cathTab = !links.catholicBibleUrl ? findTab(/天主教圣经|天主教|catholic/i) : undefined;
        const hymTab = !links.hymnSheetUrl ? findTab(/^诗歌$|^诗歌目录$/i) : undefined;

        const safeLoad = (tab?: { sheetId: number; title?: string }) =>
          tab
            ? this.loadGridCached(links.articleCatalogUrl, tab.sheetId)
                .then((g) => {
                  tick(`已拉取子表「${tab.title || tab.sheetId}」`);
                  return g;
                })
                .catch(() => [] as RichSheetGrid)
            : Promise.resolve([] as RichSheetGrid);

        [
          catalogTabGrid,
          specialCitGrid,
          digitsGrid,
          wordHymnGrid,
          churchHymnGrid,
          fallbackIdiomGrids,
          fallbackBibleGrid,
          onlineBibleGrid,
          catholicBibleGrid,
          fallbackHymnGrid,
        ] = await Promise.all([
          safeLoad(catTab),
          safeLoad(spTab),
          safeLoad(digTab),
          safeLoad(wordHymTab),
          safeLoad(churchHymTab),
          Promise.all(idTabs.map((t) => safeLoad(t))),
          safeLoad(bibTab),
          safeLoad(onBibTab),
          safeLoad(cathTab),
          safeLoad(hymTab),
        ]);
      }
    }

    const idiomUrls = (links.idiomSheetUrl || "")
      .split(/[\r\n;；]+/)
      .map((u) => u.trim())
      .filter(Boolean);

    const [
      bibleGrid,
      onlineBibleDirectGrid,
      catholicBibleDirectGrid,
      directIdiomGrids,
      specialDirectGrid,
      wordHymnDirectGrid,
      churchHymnDirectGrid,
      digitsDirectGrid,
      commonTermsGrid,
      godSaysGrid,
      wordCitationsGrid,
      hymnCitationsGrid,
      hymnGrid,
      prayerGrid,
      rosterGrid,
    ] = await Promise.all([
      links.bibleSheetUrl
        ? this.loadBibleGridSafe(links.bibleSheetUrl)
        : Promise.resolve([]),
      links.onlineBibleBackupUrl
        ? this.loadGridCached(links.onlineBibleBackupUrl).catch(() => [])
        : Promise.resolve([]),
      links.catholicBibleUrl
        ? this.loadGridCached(links.catholicBibleUrl).catch(() => [])
        : Promise.resolve([]),
      idiomUrls.length > 0
        ? Promise.all(idiomUrls.map((u) => this.loadGridCached(u).catch(() => [] as RichSheetGrid)))
        : Promise.resolve([] as RichSheetGrid[]),
      links.specialCitationsUrl
        ? this.loadGridCached(links.specialCitationsUrl).catch(() => [])
        : Promise.resolve([]),
      links.wordHymnDirUrl
        ? this.loadGridCached(links.wordHymnDirUrl).catch(() => [])
        : Promise.resolve([]),
      links.churchHymnDirUrl
        ? this.loadGridCached(links.churchHymnDirUrl).catch(() => [])
        : Promise.resolve([]),
      links.digitsSheetUrl
        ? this.loadGridCached(links.digitsSheetUrl).catch(() => [])
        : Promise.resolve([]),
      commonUrl ? this.loadGridCached(commonUrl) : Promise.resolve([]),
      links.godSaysUrl && links.godSaysUrl !== commonUrl
        ? this.loadGridCached(links.godSaysUrl)
        : Promise.resolve([]),
      wordCitUrl && wordCitUrl !== commonUrl
        ? this.loadGridCached(wordCitUrl)
        : Promise.resolve([]),
      hymnCitUrl && hymnCitUrl !== commonUrl && hymnCitUrl !== wordCitUrl
        ? this.loadGridCached(hymnCitUrl)
        : Promise.resolve([]),
      links.hymnSheetUrl
        ? this.loadHymnGridWithEpisodeKeyword(
            links.hymnSheetUrl,
            opts?.hymnEpisodeKeyword,
          )
        : Promise.resolve([]),
      prayerUrl ? this.loadGridCached(prayerUrl) : Promise.resolve([]),
      rosterUrl ? this.loadGridCached(rosterUrl) : Promise.resolve([]),
    ]);

    tick("正在汇总解析摘自、圣经与诗歌目录...");
    const articleGrid = catalogTabGrid;
    const effectiveBibleGrid = bibleGrid.length > 0 ? bibleGrid : fallbackBibleGrid;
    const effectiveOnlineBibleGrid = onlineBibleDirectGrid.length > 0 ? onlineBibleDirectGrid : onlineBibleGrid;
    const effectiveCatholicGrid = catholicBibleDirectGrid.length > 0 ? catholicBibleDirectGrid : catholicBibleGrid;
    const effectiveIdiomGrids = directIdiomGrids.length > 0 ? directIdiomGrids : fallbackIdiomGrids;
    const effectiveHymnGrid = hymnGrid.length > 0 ? hymnGrid : fallbackHymnGrid;
    const effectiveWordHymnGrid = wordHymnDirectGrid.length > 0 ? wordHymnDirectGrid : wordHymnGrid;
    const effectiveChurchHymnGrid = churchHymnDirectGrid.length > 0 ? churchHymnDirectGrid : churchHymnGrid;
    const effectiveDigitsGrid = digitsDirectGrid.length > 0 ? digitsDirectGrid : digitsGrid;

    const commonA = parseCommonTermsSheet(
      commonTermsGrid,
      links.langName,
      sharedCfg,
    );
    const commonB =
      godSaysGrid.length > 0
        ? parseCommonTermsSheet(godSaysGrid, links.langName, sharedCfg)
        : {
            godSaysText: "",
            citations: [],
            fixedTerms: new Map<string, string>(),
          };

    const isPerLangSpecialGrid =
      Boolean(links.extraCitationSheetUrl) &&
      wordCitationsGrid.length > 0 &&
      (wordCitationsGrid[0]?.length ?? 0) <= 6;

    const effectiveSpecialGrid =
      specialDirectGrid.length > 0
        ? specialDirectGrid
        : isPerLangSpecialGrid
          ? wordCitationsGrid
          : specialCitGrid;

    const wordCites =
      wordCitationsGrid.length > 0 && !isPerLangSpecialGrid
        ? parseWordCitationsSheet(wordCitationsGrid, links.langName, sharedCfg)
        : [];
    const hymnCites =
      hymnCitationsGrid.length > 0
        ? parseHymnCitationsSheet(hymnCitationsGrid, links.langName, sharedCfg)
        : [];

    const specialPrefixes =
      effectiveSpecialGrid.length > 0
        ? extractSpeakerPrefixesFromSpecialGrid(effectiveSpecialGrid, links.langName, opts?.langCols)
        : { godSaysText: "", fixedTerms: new Map<string, string>() };

    const mergedFixed = new Map<string, string>([
      ...specialPrefixes.fixedTerms,
      ...commonA.fixedTerms,
      ...commonB.fixedTerms,
    ]);

    const parsedPrayer = parseLordsPrayerSheet(
      prayerGrid,
      links.langName,
      sharedCfg,
    );

    const citations = [
      ...commonA.citations,
      ...commonB.citations,
      ...wordCites,
      ...hymnCites,
    ];
    const articles = parseArticleCatalogSheet(articleGrid, opts?.langCols);
    const hasExplicitCatalogCols = Boolean(
      opts?.langCols &&
        (opts.langCols.catalogZhBracketCol !== undefined ||
          opts.langCols.catalogTargetCiteCol !== undefined ||
          opts.langCols.catalogTargetBracketCiteCol !== undefined),
    );
    if (!hasExplicitCatalogCols) {
      parseVol4ShortCitationsFromCatalogGrid(articleGrid, articles);
    }

    const specialCitations =
      effectiveSpecialGrid.length > 0
        ? parsePerLangSpecialCitationsGrid(effectiveSpecialGrid, links.langName, opts?.langCols)
        : [];
    const digitMap = effectiveDigitsGrid.length > 0 ? parseDigitsLettersGrid(effectiveDigitsGrid) : undefined;

    const bibleEntries = parseBibleLibrarySheet(effectiveBibleGrid, opts?.langCols);
    const onlineBibleEntries =
      effectiveOnlineBibleGrid.length > 0 ? parseBibleLibrarySheet(effectiveOnlineBibleGrid, opts?.langCols) : [];
    const catholicBibleEntries =
      effectiveCatholicGrid.length > 0 ? parseBibleLibrarySheet(effectiveCatholicGrid, opts?.langCols) : [];

    const idioms = effectiveIdiomGrids.flatMap((g) => parseIdiomGlossarySheet(g, opts?.langCols));
    const isHymnTitleDirectory = effectiveHymnGrid
      .slice(0, 3)
      .some((row) => (row ?? []).some((c) => /中文题目|英文题目|稿子类别|定稿/.test((c?.text ?? "").trim())));
    const directHymnDir = isHymnTitleDirectory
      ? parseHymnCatalogIndexSheet(effectiveHymnGrid, opts?.langCols)
      : { hymns: [] as HymnEntry[], collectionDocUrl: undefined };
    const parsedHymnLines = isHymnTitleDirectory ? [] : parseHymnSheet(effectiveHymnGrid, opts?.langCols);
    const churchColsOverride: Partial<PerLanguageSheetColumnConfig> | undefined =
      opts?.langCols?.churchHymnZhCol || opts?.langCols?.churchHymnDocLinkCol || opts?.langCols?.churchHymnHeaderRow
        ? {
            hymnHeaderRow: opts.langCols.churchHymnHeaderRow ?? opts.langCols.hymnHeaderRow,
            hymnZhCol: opts.langCols.churchHymnZhCol ?? opts.langCols.hymnZhCol,
            hymnEnCol: opts.langCols.churchHymnEnCol ?? opts.langCols.hymnEnCol,
            hymnTargetCol: opts.langCols.churchHymnTargetCol ?? opts.langCols.hymnTargetCol,
            hymnDocLinkCol: opts.langCols.churchHymnDocLinkCol ?? opts.langCols.hymnDocLinkCol,
          }
        : opts?.langCols;

    const wordHymnIdx = parseHymnCatalogIndexSheet(effectiveWordHymnGrid, opts?.langCols);
    const churchHymnIdx = parseHymnCatalogIndexSheet(effectiveChurchHymnGrid, churchColsOverride);
    const hymns: HymnEntry[] = [
      ...parsedHymnLines,
      ...directHymnDir.hymns,
      ...wordHymnIdx.hymns,
      ...churchHymnIdx.hymns,
    ];
    const hymnCollectionDocUrl =
      directHymnDir.collectionDocUrl || churchHymnIdx.collectionDocUrl || wordHymnIdx.collectionDocUrl;

    const rosterEntries = parseRosterSheet(rosterGrid, links.langName, sharedCfg);

    diagLog.info(
      "资料库加载",
      `[${links.langName}] 目录 ${articles.length} 篇 / 圣经 ${bibleEntries.length} 条 / 备选网 ${onlineBibleEntries.length} 条 / 俗语 ${idioms.length} 条 / 诗歌 ${hymns.length} 首`,
    );

    return {
      langName: links.langName,
      rule,
      godSaysText: commonB.godSaysText || commonA.godSaysText || specialPrefixes.godSaysText,
      commonFixedTerms: mergedFixed,
      citations,
      ...(specialCitations.length > 0 ? { specialCitations } : {}),
      articles,
      articleDocsCache: new Map(),
      fellowshipDocsCache: new Map(),
      bibleEntries,
      ...(onlineBibleEntries.length > 0 ? { onlineBibleEntries } : {}),
      ...(catholicBibleEntries.length > 0 ? { catholicBibleEntries } : {}),
      idioms,
      hymns,
      ...(hymnCollectionDocUrl ? { hymnCollectionDocUrl } : {}),
      lordsPrayer: parsedPrayer.lines,
      ...(parsedPrayer.fullText
        ? { lordsPrayerFullText: parsedPrayer.fullText }
        : {}),
      rosterEntries,
      ...(digitMap && Object.keys(digitMap).length > 0 ? { digitMap } : {}),
    };
  }
}
