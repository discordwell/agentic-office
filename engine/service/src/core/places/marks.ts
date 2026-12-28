// Marks that people type where something is to be filled in, "[Client]", "«Client»", "<<Client>>", "{{Client}}" and
// "{Client}", and what tells their names alike. French sets its quotes with a space inside, « Client »: those are words.

const MARK = /\{\{([^{}\uFFFC]+)\}\}|\{([^{}\uFFFC]+)\}|«([^\s«»\uFFFC](?:[^«»\uFFFC]*[^\s«»\uFFFC])?)»|<<([^<>\uFFFC]+)>>|\[([^[\]\uFFFC]+)\]/gu;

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

/** Two names are one where they differ in case, spaces, `_` and `-` alone: Word itself writes "Client name" as Client_name. */
export const folded = (name: string): string => name.normalize("NFKC").toLowerCase().replace(/[\s_\u00AD\u2010-]+/gu, "");

/** The longest words in square brackets that are taken for a place and not for a clause that somebody may choose. */
const LONGEST = 60;
/** Words in square brackets that are an editor's, and no place to fill in. */
const EDITORS = /^(?:sic|recte|emphasis .*|.*\bleft blank|.*\bomitted|deleted|reserved|redacted|(?:signature|signatures?) .*|.*\bfollows?|\.{3}|…)$/iu;
/** Words with which a clause in square brackets goes on from the sentence round it, as one that somebody may choose does. */
const CLAUSE = /^(?:and|or|but|if|unless|except|including|excluding|provided|subject to|together with|und|oder|sowie|sofern|wenn|falls|einschließlich|et|ou|si|sauf|y compris|y|o|si no|salvo|incluido|e|se|incluso)\s+\S/iu;

/** Whether a typed mark that nobody gave a value for reads as a place to fill in: a bracket is often a word's. */
export function isOpen({ name, mark }: Mark): boolean {
  if (/^[●•*_]+$/u.test(name)) return mark.startsWith("[");
  if (!/\p{L}.*\p{L}/su.test(name) || name.length > LONGEST) return false;
  return !mark.startsWith("[") || !(EDITORS.test(name) || CLAUSE.test(name));
}
