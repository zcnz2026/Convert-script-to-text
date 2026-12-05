import type { PunctuationRule } from "../types/domain";

export interface HyperlinkedCell {
  text: string;
  url?: string;
  strikethroughTexts?: string[];
}

export type RichSheetGrid = HyperlinkedCell[][];

export interface CitationPair {
  keyZh: string;
  keyEn: string;
  subtitleBand: string;
  videoEffect: string;
}

export interface ArticleCatalogEntry {
  zhTitle: string;
  enTitle: string;
  targetTitle: string;
  docUrl: string;
  childDocUrls?: string[];
  zhSubtitleCite: string;
  zhBracketCite: string;
  targetCite: string;
  targetBracketCite?: string;
  targetSubtitleBandCite?: string;
  targetVol4ShortCite?: string;
  targetVol4ShortBracketCite?: string;
  targetHymnCite?: string;
}

export interface ArticleParagraph {
  chinese: string;
  english: string;
  target: string;
}

export interface BibleEntry {
  chapterRef: string;
  chinese: string;
  english: string;
  targetText: string;
  source?: string;
}

export interface IdiomEntry {
  zhVariants: string[];
  enVariants: string[];
  targetText: string;
}

export interface HymnEntry {
  zhTitle: string;
  enTitle: string;
  targetTitle: string;
  lines: ArticleParagraph[];
  targetCitation?: string;
  docUrl?: string;
}

export interface RosterEntry {
  chinese: string;
  english: string;
  episode: string;
  targetText: string;
}

export interface SpecialCitationEntry {
  zh: string;
  en: string;
  target: string;
  scope: "article" | "dash" | "subtitle";
}

export interface LanguageCatalog {
  langName: string;
  rule: PunctuationRule;
  godSaysText: string;
  commonFixedTerms: Map<string, string>;
  citations: CitationPair[];
  specialCitations?: SpecialCitationEntry[];
  articles: ArticleCatalogEntry[];
  articleDocsCache: Map<string, ArticleParagraph[]>;
  fellowshipDocsCache?: Map<string, ArticleParagraph[]>;
  aiVerifiedExcerpts?: Map<
    string,
    { targetText: string; hasEllipsisOrMod: boolean; correctionDetail?: string }
  >;
  bibleEntries: BibleEntry[];
  onlineBibleEntries?: BibleEntry[];
  catholicBibleEntries?: BibleEntry[];
  idioms: IdiomEntry[];
  hymns: HymnEntry[];
  hymnCollectionDocUrl?: string;
  lordsPrayer: ArticleParagraph[];
  lordsPrayerFullText?: string;
  rosterEntries: RosterEntry[];
  digitMap?: Record<string, string>;
}
