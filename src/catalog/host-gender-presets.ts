import { normalizeLangKey, resolvePunctuationRule } from "./lang-presets";

export type HostGender = "female" | "male" | "auto";

export type ProxyVoiceMode = "none" | "female" | "male" | "plural";

export interface SpeakerLabelPreset {
  langCode: string;
  hostFemale: string;
  hostMale: string;
  persecutionHostFemale?: string;
  persecutionHostMale?: string;
  noteTag: string;
  narrationTag?: string;
  highlightsHeading?: string;
  introHeading?: string;
  prayerHeading?: string;
  closingHeading?: string;
  dancePrefix?: string;
  perpetratorHeading?: string;
  proxyStatementFemale?: string;
  proxyStatementMale?: string;
  proxyStatementPlural?: string;
}

export const BUILTIN_SPEAKER_LABEL_PRESETS: SpeakerLabelPreset[] = [
  {
    langCode: "en",
    hostFemale: "Host:",
    hostMale: "Host:",
    noteTag: "[NOTE]",
    narrationTag: "Narration:",
    highlightsHeading: "Highlights",
    introHeading: "Introduction",
    prayerHeading: "Prayer",
    closingHeading: "Closing Remarks",
    dancePrefix: "Dance:",
    proxyStatementFemale:
      "To protect the safety of the interviewees, this testimony is recounted by an overseas sister.",
    proxyStatementMale:
      "To protect the safety of the interviewees, this testimony is recounted by an overseas brother.",
    proxyStatementPlural:
      "To protect the safety of the interviewees, these testimonies are recounted by overseas Christians.",
  },
  {
    langCode: "ar",
    hostFemale: "المضيفة:",
    hostMale: "المضيف:",
    persecutionHostFemale: "المُذيعة:",
    persecutionHostMale: "المُذيع:",
    noteTag: "[ملاحظة]",
    narrationTag: "التعليق الصوتي:",
    highlightsHeading: "أبرز الأحداث",
    introHeading: "مقدمة",
    prayerHeading: "صلاة",
    closingHeading: "كلمات ختامية",
    dancePrefix: "الرقصات:",
  },
  {
    langCode: "vi",
    hostFemale: "MC:",
    hostMale: "MC:",
    noteTag: "[Lưu ý]",
  },
  {
    langCode: "fr",
    hostFemale: "Présentatrice :",
    hostMale: "Présentateur :",
    noteTag: "[Note]",
    introHeading: "Introduction",
    closingHeading: "Conclusion",
    perpetratorHeading: "Informations sur les auteurs des faits",
    proxyStatementFemale:
      "Pour assurer la sécurité de la personne interviewée, son récit sera raconté par une chrétienne résidant à l'étranger",
    proxyStatementMale:
      "Pour assurer la sécurité de la personne interviewée, son récit sera raconté par un chrétien résidant à l'étranger",
    proxyStatementPlural:
      "Pour assurer la sécurité des personnes interviewées, leurs récits seront racontés par des chrétiens résidant à l'étranger",
  },
  {
    langCode: "es",
    hostFemale: "Presentadora:",
    hostMale: "Presentador:",
    noteTag: "[Nota]",
    introHeading: "Introducción",
    closingHeading: "Comentarios finales",
    perpetratorHeading: "Información sobre los perpetradores",
    proxyStatementFemale:
      "Para proteger la seguridad de la entrevistada, su testimonio será relatado por una cristiana en el extranjero",
    proxyStatementMale:
      "Para proteger la seguridad del entrevistado, su testimonio será relatado por un cristiano en el extranjero",
    proxyStatementPlural:
      "Para proteger la seguridad de los entrevistados, sus testimonios serán relatados por cristianos en el extranjero",
  },
  {
    langCode: "pt",
    hostFemale: "Apresentadora:",
    hostMale: "Apresentador:",
    noteTag: "[Nota]",
    introHeading: "Introdução",
    closingHeading: "Considerações finais",
    proxyStatementFemale:
      "Para proteger a segurança da entrevistada, seu relato será narrado por uma cristã do exterior",
    proxyStatementMale:
      "Para proteger a segurança do entrevistado, seu relato será narrado por um cristão do exterior",
    proxyStatementPlural:
      "Para proteger a segurança das entrevistadas, seus relatos serão narrados por cristãs do exterior",
  },
  {
    langCode: "it",
    hostFemale: "Conduttrice:",
    hostMale: "Conduttore:",
    noteTag: "[Nota]",
    introHeading: "Introduzione",
    closingHeading: "Commenti conclusivi",
    perpetratorHeading: "Informazioni sugli autori delle violenze",
    proxyStatementFemale:
      "Per proteggere l'incolumità dell'intervistata, il suo racconto sarà narrato da una cristiana residente all'estero",
    proxyStatementMale:
      "Per proteggere l'incolumità dell'intervistato, il suo racconto sarà narrato da un cristiano residente all'estero",
    proxyStatementPlural:
      "Per proteggere l'incolumità delle intervistate, i loro racconti saranno narrati da cristiane residenti all'estero",
  },
  { langCode: "pl", hostFemale: "Prowadząca:", hostMale: "Prowadzący:", noteTag: "[Uwaga]" },
  { langCode: "sk", hostFemale: "Moderátorka:", hostMale: "Moderátor:", noteTag: "[Poznámka]" },
  { langCode: "ru", hostFemale: "Ведущая:", hostMale: "Ведущий:", noteTag: "[Примечание]" },
  { langCode: "uk", hostFemale: "Ведуча:", hostMale: "Ведучий:", noteTag: "[Примітка]" },
  { langCode: "de", hostFemale: "Moderatorin:", hostMale: "Moderator:", noteTag: "[Hinweis]" },
  {
    langCode: "nl",
    hostFemale: "Presentatrice:",
    hostMale: "Presentator:",
    noteTag: "[Opmerking]",
    narrationTag: "Korte video:",
    highlightsHeading: "Hoogtepunten",
    introHeading: "Inleiding",
    prayerHeading: "Gebed",
    closingHeading: "Slotwoord",
  },
  {
    langCode: "el",
    hostFemale: "Παρουσιάστρια:",
    hostMale: "Παρουσιαστής:",
    noteTag: "[Σημείωση]",
    narrationTag: "Σύντομο βίντεο:",
    highlightsHeading: "Κύρια σημεία",
    introHeading: "Εισαγωγή",
    prayerHeading: "Προσευχή",
    closingHeading: "Επίλογος",
  },
  {
    langCode: "my",
    hostFemale: "အစီအစဉ်မှူး-",
    hostMale: "အစီအစဉ်မှူး-",
    noteTag: "[မှတ်ချက်]",
    highlightsHeading: "အသားပေးပြသချက်များ",
    closingHeading: "နိဂုံးချုပ်မှတ်ချက်များ",
  },
  {
    langCode: "hr",
    hostFemale: "Voditeljica:",
    hostMale: "Voditelj:",
    noteTag: "[Napomena]",
    introHeading: "Uvod",
    closingHeading: "Završne riječi",
  },
  {
    langCode: "ro",
    hostFemale: "Prezentatoare:",
    hostMale: "Prezentator:",
    noteTag: "[Notă]",
    introHeading: "Introducere",
    closingHeading: "Cuvânt de încheiere",
  },
  { langCode: "hu", hostFemale: "Műsorvezető:", hostMale: "Műsorvezető:", noteTag: "[Megjegyzés]" },
  { langCode: "bg", hostFemale: "Водеща:", hostMale: "Водещ:", noteTag: "[Бележка]" },
  { langCode: "tr", hostFemale: "Sunucu:", hostMale: "Sunucu:", noteTag: "[Not]" },
  { langCode: "tl", hostFemale: "Host:", hostMale: "Host:", noteTag: "[Paalala]" },
  { langCode: "sw", hostFemale: "Mtangazaji:", hostMale: "Mtangazaji:", noteTag: "[Kumbuka]" },
  { langCode: "hmn", hostFemale: "Tus Tswj:", hostMale: "Tus Tswj:", noteTag: "[Lus Cim]" },
  { langCode: "hy", hostFemale: "Հաղորդավարուհի.", hostMale: "Հաղորդավար.", noteTag: "[Ծանոթագրություն]" },
  {
    langCode: "th",
    hostFemale: "พิธีกร:",
    hostMale: "พิธีกร:",
    noteTag: "[หมายเหตุ]",
    highlightsHeading: "ไฮไลท์สำคัญ",
    introHeading: "บทนำ",
    prayerHeading: "คำอธิษฐาน",
    closingHeading: "คำกล่าวปิดท้าย",
  },
  { langCode: "lo", hostFemale: "ພິທີກອນ:", hostMale: "ພິທີກອນ:", noteTag: "[ໝາຍເຫດ]" },
  { langCode: "km", hostFemale: "ពិធីការិនី៖", hostMale: "ពិធីករ៖", noteTag: "[ចំណាំ]" },
  { langCode: "id", hostFemale: "Pembawa Acara:", hostMale: "Pembawa Acara:", noteTag: "[Catatan]" },
  { langCode: "ko", hostFemale: "진행자:", hostMale: "진행자:", noteTag: "[참고]" },
  { langCode: "ja", hostFemale: "司会：", hostMale: "司会：", noteTag: "【注】" },
];

const FEMALE_HOST_NAMES = [
  "jennifer", "catherine", "kathleen", "chang yi", "常依", "sophia", "emily", "olivia", "sarah", "anna", "maria", "linda", "roberta",
];

const MALE_HOST_NAMES = [
  "wu han", "吴涵", "joseph", "约瑟夫", "lincoln", "david", "daniel", "michael", "john", "peter", "james", "thomas", "mark",
];

export function inferHostGenderFromText(contextText: string): "female" | "male" {
  const low = (contextText || "").toLowerCase();
  if (/\bhost\s*\(\s*m(?:ale)?\s*\)/i.test(low)) return "male";
  if (/\bhost\s*\(\s*f(?:emale)?\s*\)/i.test(low)) return "female";
  for (const name of MALE_HOST_NAMES) {
    if (low.includes(name)) return "male";
  }
  for (const name of FEMALE_HOST_NAMES) {
    if (low.includes(name)) return "female";
  }
  if (/(^|[\s，,。.!])she\b|her\b|姊妹|女主播|女士/.test(low)) return "female";
  if (/(^|[\s，,。.!])he\b|his\b|弟兄|男主播|先生/.test(low)) return "male";
  return "female";
}

export function resolveSpeakerPreset(
  langName: string,
  customPresets: SpeakerLabelPreset[] = [],
): SpeakerLabelPreset {
  const rule = resolvePunctuationRule(langName);
  const code = normalizeLangKey(rule.langCode);
  const custom = customPresets.find((p) => normalizeLangKey(p.langCode) === code);
  const builtin = BUILTIN_SPEAKER_LABEL_PRESETS.find((p) => normalizeLangKey(p.langCode) === code);
  if (custom && builtin) {
    return { ...builtin, ...custom };
  }
  if (custom) return { ...custom };
  if (builtin) return { ...builtin };
  return {
    langCode: code,
    hostFemale: "Host:",
    hostMale: "Host:",
    noteTag: "[NOTE]",
  };
}

export function parseSpeakerPresetsCsv(csvText: string): SpeakerLabelPreset[] {
  const lines = (csvText || "")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const presets: SpeakerLabelPreset[] = [];
  for (let i = 0; i < lines.length; i += 1) {
    const cols = lines[i].split(/[,\t]/).map((c) => c.trim());
    if (cols.length < 3) continue;
    if (i === 0 && /lang|语种/i.test(cols[0])) continue;
    const rule = resolvePunctuationRule(cols[0]);
    presets.push({
      langCode: rule.langCode || normalizeLangKey(cols[0]),
      hostFemale: cols[1] || "Host:",
      hostMale: cols[2] || cols[1] || "Host:",
      noteTag: cols[3] || "[NOTE]",
      ...(cols[4] ? { narrationTag: cols[4] } : {}),
    });
  }
  return presets;
}
