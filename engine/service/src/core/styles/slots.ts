// w:lang's three slots (ECMA-376 17.3.2.20): w:val for Latin text, w:eastAsia for Chinese, Japanese and Korean,
// w:bidi for complex scripts (Arabic, Hebrew, Thai, the Indic scripts). A tag goes in the slot of its kind, and text
// is checked in the language of the slot of its script.

/** w:lang's slots: Latin text, East Asian text, complex-script text, in the order Word writes them. */
export const LANGUAGE_SLOTS = ["val", "eastAsia", "bidi"] as const;
export type LanguageSlot = (typeof LANGUAGE_SLOTS)[number];

const EAST_ASIAN = new Set(["zh", "ja", "ko", "yue"]);
const COMPLEX = new Set(
  "ar he iw fa ur yi ps sd ug dv syr prs ckb th lo km my bo hi bn pa gu or ta te kn ml mr sa kok ne si as".split(
    " ",
  ),
);
const EAST_SCRIPTS = new Set(["hans", "hant", "hani", "jpan", "kore", "hira", "kana", "hang"]);
const COMPLEX_SCRIPTS = new Set(
  "arab hebr syrc thaa thai laoo khmr mymr tibt deva beng guru gujr orya taml telu knda mlym sinh".split(
    " ",
  ),
);

/** The slot Word keeps a language tag in: by its script subtag where it names one, else by its language. */
export function languageSlot(tag: string): LanguageSlot {
  const [lang = "", ...rest] = tag.toLowerCase().split("-");
  const script = rest.find((s) => s.length === 4 && /^[a-z]{4}$/u.test(s));
  if (script !== undefined && script !== "latn" && script !== "cyrl")
    return EAST_SCRIPTS.has(script) ? "eastAsia" : COMPLEX_SCRIPTS.has(script) ? "bidi" : "val";
  if (script !== undefined) return "val";
  return EAST_ASIAN.has(lang) ? "eastAsia" : COMPLEX.has(lang) ? "bidi" : "val";
}

/**
 * Which of the East Asian and complex-script slots hold a copy of the Latin language `latin`, which checks no text there:
 * Word writes a run's Latin language in them too. The copy goes where the language goes; a language of the slot's own
 * kind stays.
 */
export const latinCopies = (
  latin: string | undefined,
  now: (slot: LanguageSlot) => string | null | undefined,
): LanguageSlot[] =>
  latin === undefined || latin === "" || languageSlot(latin) !== "val"
    ? []
    : LANGUAGE_SLOTS.filter((s) => s !== "val" && now(s) === latin);

/** Text of a slot's scripts, whose language the slot sets: none for Latin, which every other text falls to. */
export const SLOT_TEXT: Readonly<Record<Exclude<LanguageSlot, "val">, RegExp>> = {
  eastAsia:
    /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}]/u,
  bidi: /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}\p{Script=Tibetan}\p{Script=Devanagari}\p{Script=Bengali}\p{Script=Gurmukhi}\p{Script=Gujarati}\p{Script=Oriya}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Sinhala}]/u,
};

/** The slot whose language checks `text`: East Asian or complex script where it holds one, else Latin. */
export const textSlot = (text: string): LanguageSlot =>
  SLOT_TEXT.eastAsia.test(text) ? "eastAsia" : SLOT_TEXT.bidi.test(text) ? "bidi" : "val";
