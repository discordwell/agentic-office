// Marks that people type where something is to be filled in, "[Client]", "«Client»", "<<Client>>", "{{Client}}" and
// "{Client}", and what tells their names alike. French sets its quotes with a space inside, « Client »: those are words,
// and so is a quotation that holds a place, «[Client]».

const MARK = /\{\{\{([^{}\uFFFC]+)\}\}\}|\{\{([^{}\uFFFC]+)\}\}|\{([^{}\uFFFC]+)\}|«([^\s«»\uFFFC](?:[^«»\uFFFC]*[^\s«»\uFFFC])?)»|<<([^<>\uFFFC]+)>>|\[\[([^[\]\uFFFC]+)\]\]|\[([^[\]\uFFFC]+)\]/gu;

export interface Mark {
  readonly name: string;
  /** The mark with its brackets. */
  readonly mark: string;
  readonly from: number;
  readonly to: number;
  /** Where its name begins, whose look a value takes. */
  readonly nameAt: number;
}

export function marksIn(text: string): Mark[] {
  return [...text.matchAll(MARK)].flatMap((m) => {
    const inner = m.slice(1).find((x) => x !== undefined) ?? "";
    const name = inner.trim();
    if (name === "") return [];
    const held = m[0].startsWith("«") ? marksIn(inner) : [];
    if (held.length > 0) return held.map((x) => ({ ...x, from: x.from + m.index + 1, to: x.to + m.index + 1, nameAt: x.nameAt + m.index + 1 }));
    return [{ name, mark: m[0], from: m.index, to: m.index + m[0].length, nameAt: m.index + m[0].indexOf(name) }];
  });
}

/**
 * Two names are one where they differ in case, spaces, line ends, apostrophes, `_` and `-` alone: Word itself writes
 * "Client name" as Client_name, and curls the apostrophe that somebody types.
 */
export const folded = (name: string): string => name.normalize("NFKC").toLowerCase().replace(/[\s_\u00AD\u2010'’‘ʼ↵⇥-]+/gu, "");

/** The longest words that are taken for a place and not for a clause that somebody may choose, or a sentence quoted. */
const LONGEST = 60;
/** Words in square brackets that are an editor's, and no place to fill in. */
const EDITORS = /^(?:sic|recte|emphasis .*|.*\bleft blank|.*\bomitted|deleted|reserved|redacted|signatures? (?:page|block|illegible|omitted|appears?|on file)\b.*|.*\bfollows?|\.{3}|…)$/iu;
/** Words with which a clause in square brackets goes on from the sentence round it, as one that somebody may choose does. */
const CLAUSE = /^(?:and|or|but|if|unless|except|including|excluding|provided|subject to|together with|und|oder|sowie|sofern|wenn|falls|einschließlich|sauf|y compris|si no|salvo|incluido|incluso)\s+\S/iu;
/** Those of them that are a letter or two, which a name can begin with: "[E Street]". */
const SHORT = /^(?:et|ou|si|y|o|e|se)\s+\S/u;

/** What a chemist's formula, a workbook's own words and an address have in brackets: "[M+H]", "[#Headers]", "[info@heron.example]". */
const NO_NAME = /^#\S|=|^\S*[@+]\S*$|:\/\/|^www\./u;
const UNITS = "bar|bps|cal|deg|dpi|dBA?|gal|gpm|hrs|kcal|kHz|kPa|kWh?|lbs|mbar|min|mmol|mol|mph|msec|pcs|ppb|ppm|psi|pts|rad|rpm|sec|sqm|std|vol|yrs|GHz|GWh|MHz|MPa|MWh?";
/** A unit or a currency, "[min]", "[km/h]", "[EUR]", a source, "[PLDI’15]", "[Smith 2019]", or a standard's number: words that a heading or a text has in brackets. */
const NO_PLACE = new RegExp(
  String.raw`^(?:\p{Ll}{1,2}|${UNITS}|\S*\p{L}/(?:\p{L}{1,2}|day|cap|${UNITS})|EUR|USD|GBP|CHF|JPY|CNY|SEK|NOK|DKK|PLN|CZK|HUF|RUB|INR|AUD|CAD|\S*\p{L}[’'-]?\d{2,}\p{L}?|\p{Lu}\p{L}+(?: et al\.?)?,? \d{4}\p{L}?)$`,
  "u",
);

/** What a program has in curly brackets: a command of a template, "{{#each boats}}", data, "{"age": 5}", or a style, "{ color: red }". */
const CODE = /^[#/^>!%&]|["%;=]|:\s/u;

/** "maybe": a place to fill in or a quotation, which nothing in the file tells apart. */
export type Openness = "sure" | "maybe";

/** How a typed mark that nobody gave a value for reads; null for words of the text, as a bracket often is a word's. */
export function readsAs({ name, mark }: Pick<Mark, "name" | "mark">): Openness | null {
  if (/^[●•*_]+$/u.test(name)) return mark.startsWith("[") ? "sure" : null;
  if (/^(?:tbd|tbc)$/iu.test(name)) return "sure";
  if (!/\p{L}.*\p{L}/su.test(name) || name.length > LONGEST) return null;
  // Many a language quotes in these signs, and defines its terms in them, («Vermieterin»); no word has a "_".
  if (mark.startsWith("«")) return name.includes("_") ? "sure" : "maybe";
  if (mark.startsWith("{")) return CODE.test(name) ? null : "sure";
  return mark.startsWith("[") && [EDITORS, CLAUSE, SHORT, NO_NAME, NO_PLACE].some((no) => no.test(name)) ? null : "sure";
}
