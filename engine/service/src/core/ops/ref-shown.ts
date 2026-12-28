// What a REF field shows of its bookmark: the paragraph's number, by \r and \n and \w, or the bookmarked words. Word
// writes a number alone, "(b)", or after those of the levels above it, "5.1(b)", without the stop at its end; a file
// from another program may keep the stops. So the form is read off the result the field had: the one that gives it
// from the numbers before gives the new one from those after, and a result no form gives is left.
import { fieldName } from "../wml/index.ts";

/** What a bookmark stands for in one state of the file. */
export interface Target {
  /** The numbers above its paragraph's in the list, the highest level's first, and its own; none in no list. */
  readonly numbers: readonly string[];
  /** The words between its ends; null where they are not one paragraph's, or it moved. */
  readonly words: string | null;
  /** The number of the footnote or endnote whose mark stands between its ends; null for none. */
  readonly note: string | null;
  /** Where its paragraph stands in the body. */
  readonly at: number;
  /** The change moved its paragraph. */
  readonly moved: boolean;
}

/**
 * What a reference shows less the direction signs round it, which print nothing: where a language that runs from the
 * right may stand in the file, Word puts U+200E before a number, in a run of its own.
 */
export function signsApart(shown: string): { readonly lead: string; readonly words: string; readonly tail: string } {
  const [, lead = "", words = "", tail = ""] =
    /^([\p{Bidi_C}\s]*)(.*?)([\p{Bidi_C}\s]*)$/su.exec(shown) ?? [];
  const signs = (s: string): string => s.replace(/\s/gu, "");
  return { lead: signs(lead), words, tail: signs(tail) };
}

const ENDS: readonly ((s: string) => string)[] = [
  (s) => s,
  (s) => s.replace(/\.+$/u, ""),
  (s) => s.replace(/[.)]+$/u, ""),
];
/** \t: a number less the words before it, "3" of "Section 3". */
const LEADS: readonly ((s: string) => string)[] = [(s) => s, (s) => s.replace(/^.*\s/u, "")];

/** A form of a number: how many levels above it stands after, and what becomes of its ends and its words. */
interface Form {
  readonly up: number;
  readonly inner: number;
  readonly end: number;
  readonly lead: number;
}

/** How many levels above a number belong before it: up to one that it holds already, as 5.1 holds 5. */
function fullUp(numbers: readonly string[]): number {
  let up = 0;
  for (let k = numbers.length - 1; k > 0; k--) {
    const above = ENDS[1]?.(numbers[k - 1] ?? "") ?? "";
    if ((numbers[k] ?? "").startsWith(above)) break;
    up += 1;
  }
  return up;
}

function written(numbers: readonly string[], f: Form): string {
  const own = numbers.slice(numbers.length - 1 - f.up);
  const parts = own.map((s, k) => {
    const end = k === own.length - 1 ? f.end : f.inner;
    return LEADS[f.lead]?.(ENDS[end]?.(s) ?? s) ?? s;
  });
  return parts.join("");
}

/** The first form that writes `shown` from these numbers, the plainest first; null for none. */
function formOf(numbers: readonly string[], shown: string): Form | null {
  for (let up = 0; up < numbers.length; up++)
    for (const lead of LEADS.keys())
      for (const inner of ENDS.keys())
        for (const end of ENDS.keys()) {
          const f = { up, inner, end, lead };
          if (written(numbers, f) === shown) return f;
        }
  return null;
}

/** How a number stands in the words of a reference. */
export interface NumberForm {
  /** No level above belongs before it: every switch writes it so. */
  readonly plain: boolean;
  /** With every level above that belongs before it. */
  readonly full: boolean;
  /** Less a level that belongs before it, "(b)" of 5.1(b). */
  readonly alone: boolean;
  /** Less the words before it, "3" of "Section 3". */
  readonly bare: boolean;
}

/** How `shown` writes these numbers, or null where it is no form of them. */
export function writtenAs(numbers: readonly string[], shown: string): NumberForm | null {
  const form = numbers.length === 0 ? null : formOf(numbers, shown);
  if (form === null) return null;
  const full = fullUp(numbers);
  return { plain: full === 0, full: form.up >= full, alone: form.up < full, bare: form.lead > 0 };
}

/**
 * The word for where the bookmark stands from the field, "above" or "below", as Word writes it after the change; null
 * for another language's word, where one of the two moved.
 */
export function sideNow(word: string, now: Place, field: Place): string | null {
  if (word === "above" || word === "below") return now.at < field.at ? "above" : "below";
  return now.moved || field.moved ? null : word;
}

/** Where a field's paragraph stands in the body after the change, and whether the change moved it. */
export type Place = Pick<Target, "at" | "moved">;

/** What a reference shows after a change: its new result, null where it stays, "left" where it cannot be worked out. */
export type Shown = { readonly text: string } | "left" | null;

const SHOWS: ReadonlySet<string> = new Set(["REF", "NOTEREF"]);
/** Whether a field of this name shows what its bookmark stands for: shownNow has nothing to say of any other. */
export const showsTarget = (kind: string): boolean => SHOWS.has(kind);

export function shownNow(
  instr: string,
  shown: string,
  was: Target,
  now: Target,
  field: Place,
): Shown {
  const kind = fieldName(instr);
  if (!showsTarget(kind)) return null;
  if (kind === "NOTEREF") {
    const { lead, words, tail } = signsApart(shown);
    if (was.note === now.note || now.note === words) return null;
    return was.note === words && now.note !== null ? { text: `${lead}${now.note}${tail}` } : "left";
  }
  const code = instr.trim().split(/\s+/u);
  const has = (s: string): boolean => code.some((w) => w.toLowerCase() === s);
  const { lead, words: result, tail } = signsApart(shown);
  const said = (text: string): Shown => (text === result ? null : { text: `${lead}${text}${tail}` });
  const [, number = result, word = ""] = has("\\p")
    ? (/^(?:(.*\S)\s+)?(\S+)$/u.exec(result) ?? [])
    : [];
  const side = word === "" ? "" : sideNow(word, now, field);
  if (!["\\r", "\\n", "\\w"].some(has)) {
    if (has("\\p")) return side === null ? "left" : said(side);
    if (was.words === null || now.words === null || was.words === now.words) return null;
    if (was.words.trim() !== result) return null;
    return now.words.trim() === "" ? "left" : said(now.words.trim());
  }
  const same = was.numbers.join("\n") === now.numbers.join("\n");
  if (now.numbers.length === 0 || was.numbers.length === 0) return same ? null : "left";
  const form = formOf(was.numbers, number);
  if (form === null) return same || formOf(now.numbers, number) !== null ? null : "left";
  const up =
    form.up > 0 && form.up === fullUp(was.numbers)
      ? fullUp(now.numbers)
      : Math.min(form.up, now.numbers.length - 1);
  const next = written(now.numbers, { ...form, up });
  return side === null ? "left" : said(side === "" ? next : `${next} ${side}`);
}
