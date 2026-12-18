import { resolvePunctuationRule } from "./lang-presets";

export const DEFAULT_HANDOFF_LANG_PREFIX: Record<string, string> = {
  en: "ZH-EN",
  es: "EN-ES",
  pt: "EN-PT",
  fr: "EN-FR",
  it: "EN-IT",
  ru: "EN-RU",
  uk: "EN-UA",
  pl: "EN-PL",
  tl: "EN-TL",
  ne: "EN-NE",
  ro: "EN-RO",
  hi: "EN-HI",
  id: "EN-ID",
  my: "EN-MY",
  hu: "EN-HU",
  vi: "EN-VN",
  el: "EN-EL",
  ko: "EN-KO",
  de: "EN-DE",
  ar: "EN-AR",
  sr: "EN-SR",
  bg: "EN-BG",
  sk: "EN-SK",
  th: "EN-TH",
  km: "EN-KM",
  he: "EN-HE",
  hr: "EN-HR",
  nl: "EN-NL",
  lo: "EN-LO",
  sw: "EN-SW",
  hy: "EN-HY",
  ka: "EN-KA",
  mn: "EN-MN",
  ja: "EN-JA",
  hmn: "EN-HMN",
};

const STANDARD_PROXY_TOP_HEADER =
  `Please use the provided template and change the people and country name according to the English\n\n` +
  `Please break this sentence into two lines after translating it by using "//"`;

/**
 * Exact 32-language special proxy subtitle presets parsed from 《特殊模板.xlsx》.
 * - `fullInstruction: true` means the preset cell in 《特殊模板.xlsx》 already includes its own complete English instructions.
 * - `fullInstruction: false` means 《特殊模板.xlsx》 specifies combining the top instruction header + the language-specific template block below.
 */
export const BUILTIN_SPECIAL_PROXY_TEMPLATES: Record<
  string,
  { body: string; fullInstruction: boolean }
> = {
  es: {
    fullInstruction: false,
    body: `This testimony of Cyrus from the Philippines // is recounted by Angelo\n\nTestimonio de Cyrus, de Filipinas,@narrado por Waldemar`,
  },
  pt: {
    fullInstruction: false,
    body: `Este testemunho de Bertha, de Mianmar, foi contado por Claire`,
  },
  fr: {
    fullInstruction: true,
    body:
      `Please update the template below with the names of the people and countries in English in column F.\n\n` +
      `Please break this sentence into two lines after translating it by using "//"\n\n` +
      `Ce témoignage de Florence, d'Indonésie, est raconté par Xiao Ning`,
  },
  pl: {
    fullInstruction: false,
    body:
      `This testimony of Georgina from Myanmar is recounted by Julia\n` +
      `To świadectwo Georginy z Mjanmy relacjonuje Julia`,
  },
  it: {
    fullInstruction: false,
    body: `Questa testimonianza di Bertha, dal Myanmar, //è raccontata da Claire`,
  },
  ru: {
    fullInstruction: true,
    body:
      `Please update the template below with the names of the people and countries in English in column F.\n\n` +
      `Please break this sentence into two lines after translating it by using "//"\n\n` +
      `Данное свидетельство Эйдена из Мьянмы пересказано Луисом`,
  },
  tl: {
    fullInstruction: false,
    body: `Ang patotoong ito ni Claire mula sa Myanmar ay isinalaysay ni Una`,
  },
  km: {
    fullInstruction: true,
    body:
      `Please update the template below with the names of the people and countries in English in column F.\n` +
      `Please break this sentence into two lines after translating it by using "//"\n` +
      `ទីបន្ទាល់របស់សេណែន ដែលមកពីប្រទេសឥណ្ឌានេះ ត្រូវបានដំណាលប្រាប់ដោយ រ៉ាមសេស`,
  },
  id: {
    fullInstruction: false,
    body: `Kesaksian Ayden dari Myanmar ini //diceritakan kembali oleh Louis`,
  },
  ne: {
    fullInstruction: false,
    body: `थाइल्याण्डकी केल्सीको यो गवाही अन्जली राईद्वारा सुनाइएको हो`,
  },
  hi: {
    fullInstruction: false,
    body: `म्यांमार के ऐडन की इस गवाही को शुभम ने बयान किया है`,
  },
  ro: {
    fullInstruction: true,
    body:
      `1. Please use the provided template and change the people and country name according to the English\n\n` +
      `EN:This testimony of Shara from the Philippines is recounted by Katy\n` +
      `RO：Această mărturie a Shara din Filipine e relatată de Katy\n\n` +
      `2. Please break this sentence into two lines after translating it by using "//"`,
  },
  hu: {
    fullInstruction: false,
    body:
      `This testimony of Brother Lu Yuzhu from@South Korea is recounted by Brother Lin Yaoguang\n\n` +
      `A dél-koreai Martin vallomását //Gerry meséli el`,
  },
  vi: {
    fullInstruction: false,
    body: `Đây là chứng ngôn của Jonah đến từ Myanmar do Liam thuật lại`,
  },
  my: {
    fullInstruction: false,
    body: `မြန်မာမှ အိုင်မူ၏ ဤသက်သေခံချက်ကို လူးအစ်က အသေးစိတ် ပြန်လည်ပြောပြသည်`,
  },
  el: {
    fullInstruction: false,
    body: `Αυτήν τη μαρτυρία της Ντέβε από τις Φιλιππίνες // την αφηγείται η Στέλα`,
  },
  ko: {
    fullInstruction: false,
    body:
      `此经历见证的主人公为海地的Fanie Tercina，由Heather代讲\n` +
      `해당 체험 간증의 저자는 아이티의 파니 터시나 자매이며, 헤더 자매가 대신 간증하였습니다`,
  },
  de: {
    fullInstruction: false,
    body: `Dieses Zeugnis von Ayden aus Myanmar wird von Angelo erzählt`,
  },
  sr: {
    fullInstruction: true,
    body:
      `1. Please use the template below to modify the corresponding name and country according to the English\n` +
      `EN: This testimony of Julia from Poland is recounted by Stella\n` +
      `SR: Ovo svedočenje Julije iz Poljske // prepričava Stela\n\n` +
      `2. Please break this sentence into two lines after translating it by using "//"`,
  },
  bg: {
    fullInstruction: false,
    body: `Това свидетелство на Трейси от Мианмар е разказано от Мила`,
  },
  he: {
    fullInstruction: true,
    body:
      `Please update the template below with the names of the people and countries in English in column F.\n\n` +
      `Please break this sentence into two lines after translating it by using "//"\n\n` +
      `האחות בסרטון זה מתארת עדות//של חברת כנסייה אחרת`,
  },
  th: {
    fullInstruction: false,
    body: `คำพยานของไอเดนจากพม่านี้ได้รับการบอกเล่าโดยลูอิส`,
  },
  ar: {
    fullInstruction: false,
    body:
      `This testimony of Nolan from Myanmar is recounted by Louis\n` +
      `هذه الشهادة تخص نولان من ميانمار // يرويها لويس`,
  },
  sk: {
    fullInstruction: false,
    body: `Toto svedectvo Jonáša z Mjanmarska podáva Liam`,
  },
  uk: {
    fullInstruction: false,
    body: `Свідчення Шари з Філіппін //переповіла Юлія`,
  },
  hr: {
    fullInstruction: false,
    body: `Ovo svjedočanstvo Julije iz Poljske // prepričava Stella`,
  },
  nl: {
    fullInstruction: true,
    body:
      `1. Please use the template below to modify the corresponding name and country according to the English\n` +
      `EN: This testimony of Joselyn from Ecuador is recounted by Hannah\n` +
      `Dutch: Dit getuigenis van Joselyn uit Ecuador wordt verteld door Hannah\n` +
      `2. Please break this sentence into two lines after translating it by using "//"`,
  },
  lo: {
    fullInstruction: true,
    body:
      `1. Please use the template below to modify the corresponding name and country according to the English\n` +
      `EN: This testimony of Nina from Côte d'Ivoire is recounted by Naomi\n` +
      `LAO: ຄຳພະຍານນີ້ຂອງນີນ່າຈາກປະເທດກົດດີວົວແມ່ນຖືກເລົ່າຄືນໂດຍນາໂອມີ\n` +
      `2. Please break this sentence into two lines after translating it by using "//"`,
  },
  hy: {
    fullInstruction: false,
    body: `Մյանմայից Ջորջինայի այս վկայությունը//վերապատմում է Ջուլիան`,
  },
  ka: {
    fullInstruction: false,
    body: `ამ ვიდეოში xxx მოგვითხრობს // მიანმარელი ჯორջინას დამოწმებას`,
  },
};

export function resolveDefaultHandoffPrefix(langOrCode: string, customPrefix?: string): string {
  const cleanCustom = (customPrefix || "").trim();
  if (cleanCustom) return cleanCustom;
  const rule = resolvePunctuationRule(langOrCode);
  return DEFAULT_HANDOFF_LANG_PREFIX[rule.langCode] || `EN-${rule.langCode.toUpperCase()}`;
}

export function resolveHandoffSpecialProxyNote(
  langOrCode: string,
  originalHNote: string,
  customOverride?: string,
): { text: string; foundPreset: boolean } {
  const cleanOverride = (customOverride || "").trim();
  const rule = resolvePunctuationRule(langOrCode);
  const preset = cleanOverride
    ? {
        body: cleanOverride,
        fullInstruction: /Please\s+(?:use|update)\s+the/i.test(cleanOverride),
      }
    : BUILTIN_SPECIAL_PROXY_TEMPLATES[rule.langCode];

  if (!preset || !preset.body.trim()) {
    return { text: originalHNote, foundPreset: false };
  }

  if (preset.fullInstruction) {
    return { text: preset.body.trim(), foundPreset: true };
  }

  const orig = (originalHNote || "").trim();
  if (/XX\s*目标语言的模[版板]/i.test(orig)) {
    return {
      text: orig.replace(/XX\s*目标语言的模[版板].*$/is, preset.body.trim()),
      foundPreset: true,
    };
  }
  if (/Please\s+(?:use|update)\s+the/i.test(orig)) {
    return {
      text: `${orig}\n\n${preset.body.trim()}`,
      foundPreset: true,
    };
  }
  return {
    text: `${STANDARD_PROXY_TOP_HEADER}\n\n${preset.body.trim()}`,
    foundPreset: true,
  };
}

export function extractDurationMinutesTag(h1Text: string): string {
  const raw = (h1Text || "").trim();
  if (!raw) return "( mins)";
  const m = /(\d+(?:\.\d+)?)\s*(?:mins?|minutes?|分钟)/i.exec(raw);
  if (m) return `(${m[1]} mins)`;
  const numOnly = /(\d+(?:\.\d+)?)/.exec(raw);
  if (numOnly) return `(${numOnly[1]} mins)`;
  return "( mins)";
}

export function getTodayYmd(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}${m}${d}`;
}

/**
 * Formats the exact handoff title per specification:
 * `{语系前缀} {F3英文标题}-{YYYYMMDD} ({H1时长})`
 * Example: `EN-UA Why Was I Always Competing with Others?-20261217 (12 mins)`
 */
export function formatHandoffOutputName(
  langPrefix: string,
  f3EnglishTitle: string,
  fallbackTitle: string,
  dateYmd: string,
  h1RawText: string,
  forLocalWindowsFile = false,
): string {
  const pfx = (langPrefix || "EN-XX").trim();
  const cleanEnTitle = (f3EnglishTitle || fallbackTitle || "Untitled")
    .replace(/[\r\n]+/g, " ")
    .replace(/\s{2,}/g, " ")
    .trim();
  const cleanDate = (dateYmd || getTodayYmd()).replace(/[^0-9]/g, "") || getTodayYmd();
  const minsTag = extractDurationMinutesTag(h1RawText);
  const fullTitle = `${pfx} ${cleanEnTitle}-${cleanDate} ${minsTag}`;

  if (!forLocalWindowsFile) {
    return fullTitle;
  }

  return fullTitle
    .replace(/\?/g, "？")
    .replace(/:/g, "：")
    .replace(/[\\/*"< >|]/g, (ch) => (ch === " " ? " " : "_"));
}
