// The language and the format a new date field takes where its line names no format (ECMA-376 17.5.2.7, 17.5.2.18): those
// of the document. A file most programs make says it is en-US whatever its words are, so there the words tell.
import { languageOfWords } from "../starters/language.ts";
import { dateNames } from "./date.ts";

export interface DateUse {
  readonly lid: string;
  readonly format: string;
}

const US = /^en-US$/iu;
const [DAY, MONTH] = [String.raw`\d{1,2}(?:st|nd|rd|th)?`, `(?:${dateNames(null).months.join("|")})`];
const count = (text: string, form: string): number => text.match(new RegExp(form, "gu"))?.length ?? 0;
/** Whether English words write more dates as 14 May than as May 14. */
const dayFirst = (words: string): boolean =>
  count(words, String.raw`\b${DAY} ${MONTH}\b`) > count(words, String.raw`\b${MONTH} ${DAY}\b`);

/** A language as Word names it, with the region most of its writers live in: "de" is de-DE. */
function regional(tag: string): string {
  const { language, region } = new Intl.Locale(tag).maximize();
  return region === undefined ? language : `${language}-${region}`;
}

const letters = (part: Intl.DateTimeFormatPart): string => {
  if (part.type === "day") return part.value.length === 1 ? "d" : "dd";
  if (part.type === "month") return part.value.length === 1 ? "M" : "MM";
  if (part.type === "year") return "yyyy";
  return /\p{L}/u.test(part.value) ? `'${part.value}'` : part.value;
};

/** The language's own short date in a date field's letters, its year whole: dd.MM.yyyy, yyyy-MM-dd. */
function shortDate(lid: string): string {
  try {
    const own = new Intl.DateTimeFormat(lid, {
      dateStyle: "short",
      calendar: "gregory",
      numberingSystem: "latn",
      timeZone: "UTC",
    });
    return own.formatToParts(Date.UTC(2001, 2, 4)).map(letters).join("");
  } catch {
    // A language tag the runtime cannot read (the file's own w:lang).
    return "yyyy-MM-dd";
  }
}

/** `marked`: the language the document's text is marked with; `words`: the text round the field and in it. */
export function usualDate(marked: string | undefined, words: string): DateUse {
  const own = marked ?? "en-US";
  const spoken = US.test(own) ? languageOfWords(words) : null;
  const lid = spoken === null || spoken === "en" ? own : regional(spoken);
  if (!/^en(?:-|$)/iu.test(lid)) return { lid, format: shortDate(lid) };
  return { lid, format: US.test(lid) && !dayFirst(words) ? "MMMM d, yyyy" : "d MMMM yyyy" };
}
