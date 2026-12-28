// Marks that people type where something is to be filled in, "[Client]", "«Client»", "<<Client>>", "{{Client}}" and
// "{Client}", and what tells their names alike. French sets its quotes with a space inside, « Client »: those are words.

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
    return [{ name, mark: m[0], from: m.index, to: m.index + m[0].length, nameAt: m.index + m[0].indexOf(name) }];
  });
}

/**
 * Two names are one where they differ in case, spaces, line ends, apostrophes, `_` and `-` alone: Word itself writes
 * "Client name" as Client_name, and curls the apostrophe that somebody types.
 */
export const folded = (name: string): string => name.normalize("NFKC").toLowerCase().replace(/[\s_\u00AD\u2010'’‘ʼ↵⇥-]+/gu, "");

/** The longest words in square brackets that are taken for a place and not for a clause that somebody may choose. */
const LONGEST = 60;
/** Words in square brackets that are an editor's, and no place to fill in. */
const EDITORS = /^(?:sic|recte|emphasis .*|.*\bleft blank|.*\bomitted|deleted|reserved|redacted|signatures? (?:page|block|illegible|omitted|appears?|on file)\b.*|.*\bfollows?|\.{3}|…)$/iu;
/** Words with which a clause in square brackets goes on from the sentence round it, as one that somebody may choose does. */
const CLAUSE = /^(?:and|or|but|if|unless|except|including|excluding|provided|subject to|together with|und|oder|sowie|sofern|wenn|falls|einschließlich|sauf|y compris|si no|salvo|incluido|incluso)\s+\S/iu;
/** Those of them that are a letter or two, which a name can begin with: "[E Street]". */
const SHORT = /^(?:et|ou|si|y|o|e|se)\s+\S/u;

/** What a chemist's formula, a workbook's own words and an address have in brackets: "[M+H]", "[#Headers]", "[info@heron.example]". */
const NO_NAME = /^#\S|=|^\S*[@+]\S*$|:\/\/|^www\./u;
/** A unit or a currency, "[min]", "[km/h]", "[EUR]", a source, "[PLDI’15]", "[Smith 2019]", or a standard's number: words that a heading or a text has in brackets. */
const NO_PLACE = /^(?:(?!(?:day|fax|fee|sum|age|tax|sex|job|who|tag|ort|tel|nom)$)\p{Ll}{1,3}|\S*\p{L}\/\p{L}{1,3}|EUR|USD|GBP|CHF|JPY|CNY|SEK|NOK|DKK|PLN|CZK|HUF|RUB|INR|AUD|CAD|\S*\p{L}[’'-]?\d{2,}\p{L}?|\p{Lu}\p{L}+(?: et al\.?)?,? \d{4}\p{L}?)$/u;

/** What a program has in curly brackets: a command of a template, "{{#each boats}}", data, "{"age": 5}", or a style, "{ color: red }". */
const CODE = /^[#/^>!%&]|["%;=]|:\s/u;

/** Whether a typed mark that nobody gave a value for reads as a place to fill in: a bracket is often a word's. */
export function isOpen({ name, mark }: Mark): boolean {
  if (/^[●•*_]+$/u.test(name)) return mark.startsWith("[");
  if (/^(?:tbd|tbc)$/iu.test(name)) return true;
  if (!/\p{L}.*\p{L}/su.test(name) || name.length > LONGEST) return false;
  // Many a language quotes in these signs: a place has a name of one piece there, as a merge field has.
  if (mark.startsWith("«")) return /^\p{Script=Latin}[\p{Script=Latin}\d]*(?:_[\p{Script=Latin}\d]+)*$/u.test(name);
  if (mark.startsWith("{")) return !CODE.test(name);
  return !mark.startsWith("[") || !(EDITORS.test(name) || CLAUSE.test(name) || SHORT.test(name) || NO_NAME.test(name) || NO_PLACE.test(name));
}
