// How the entries of a table of contents part a heading's number from its words: by a tab, as Word writes one after
// a list's number or for a tab in the heading, or by a space, as after a number the list sets a space after. The
// table's old entries show which: the one of the same words, else one of the same level with a number of that form, and
// whether a tab stands before the number too, as where the numbers end at one place under each other. A table whose
// entries write a number in a form of their own, "1" for the heading "1. Rent" or "Schedule 1" for "Schedule 1: Rent",
// goes on in it.
import { remembering, TOKENS } from "@agentic-office/contracts/marks";
import type { ContentsHeld } from "@agentic-office/types";
import type { OldEntry } from "./fields.ts";

/** An entry's words as they compare: a tab or a break a space. */
export const words: (text: string) => string = remembering((text) =>
  text
    .replace(/[⇥↵\t\n]/gu, " ")
    .replace(/\s+/gu, " ")
    .trim(),
);
/** The same of a text with tokens in it: a field's shown text, no other object. */
export const plainWords: (text: string) => string = remembering((text) =>
  words(text.replace(/⟦field [^⟦⟧]*?: "([^⟦⟧]*)"⟧/gu, "$1").replace(TOKENS, "")),
);

/** What stands before an entry's words with any figure as 0, and any letter or roman number alone as A or a. */
const form = (lead: string): string =>
  words(lead)
    .replace(/\d+/gu, "0")
    .replace(/(?<!\p{L})(?:[A-Z]|[IVXLC]+)(?!\p{L})/gu, "A")
    .replace(/(?<!\p{L})(?:[a-z]|[ivxlc]+)(?!\p{L})/gu, "a");

/** Whether a form ends in a number: "0.", "Schedule 0", "(a)", "A0". */
const numbered = (f: string): boolean => /(?:0|(?<!\p{L})[Aa])[^\p{L}\d\s]*$/u.test(f);

/**
 * What an entry shows before a heading's `text`: "" for nothing, `label`, the number its list gives, or another
 * number; null where the entry is of other words.
 */
export function leadBefore(shown: string, label: string, text: string): string | null {
  if (!shown.endsWith(text)) return null;
  const before = shown.slice(0, shown.length - text.length);
  const lead = before.trimEnd();
  if (lead === "") return "";
  return lead !== before && (lead === words(label) || numbered(form(lead))) ? lead : null;
}

/** Each start of `text` before a space or a tab, with whether a tab stands there. */
const starts = (text: string): { lead: string; tab: boolean }[] =>
  [...text.matchAll(/[⇥\s]+/gu)].map((m) => ({
    lead: text.slice(0, m.index),
    tab: m[0].includes("⇥"),
  }));

/** A heading's number and its words: the number its list gives, else each one that may be typed before the words. */
const splits = (label: string, text: string): { lead: string; rest: string }[] =>
  label !== ""
    ? [{ lead: label, rest: text }]
    : starts(text).flatMap(({ lead }) =>
        /^\S+(?: \S+)?$/u.test(lead) && numbered(form(lead))
          ? [{ lead, rest: text.slice(lead.length + 1) }]
          : [],
      );

/** An entry's words with no number before them; whole where they start with none. */
export const unnumbered = (shown: string): string =>
  splits("", words(shown))[0]?.rest ?? words(shown);

type Start = NonNullable<ContentsHeld["starts"]>[number];
const FIGURES = /[\p{L}\p{N}]+/gu;
const figures = (lead: string): string => form((lead.match(FIGURES) ?? []).join(" "));

/**
 * How the entry `e` of a heading starts where its number is not written as the heading's own, `as` "" where a number
 * typed in the heading is left out; null where it is written so, or the entry is of another heading.
 */
export function startOf(e: OldEntry, label: string, text: string): Start | null {
  for (const { lead, rest } of splits(label, text)) {
    const cuts = [0, ...[...e.words.matchAll(/[⇥\s]+/gu)].map((m) => m.index + m[0].length)];
    const cut = cuts.find((k) => words(e.words.slice(k)) === rest);
    if (cut === undefined || e.level === null) continue;
    const as = e.words.slice(0, cut);
    if (as === "" ? label !== "" : figures(as) !== figures(lead) || form(as) === form(lead)) continue;
    return { level: e.level, of: form(lead), as };
  }
  return null;
}

/** An entry that starts as `starts` has those of its level and form of number start; null where it tells of none. */
function started(starts: readonly Start[], level: number, label: string, text: string): string | null {
  for (const { lead, rest } of splits(label, text)) {
    const like = starts.find((s) => s.level === level && s.of === form(lead));
    if (like === undefined) continue;
    const own = lead.match(FIGURES) ?? [];
    let k = 0;
    return `${like.as.replace(FIGURES, (was) => own[k++] ?? was)}${rest}`;
  }
  return null;
}

/** How the old entries of a level stand their numbers: what stands before one, and whether a tab does after it. */
interface Numbered {
  readonly before: string;
  readonly tab: boolean;
}

/** How an old entry of `level` stands a number of this form; null when none has such a number. */
function numberedAs(old: readonly OldEntry[], level: number, lead: string): Numbered | null {
  const wanted = form(lead);
  if (!numbered(wanted)) return null;
  for (const e of old) {
    if (e.level !== level) continue;
    const at = starts(e.words).find((s) => form(s.lead) === wanted);
    if (at !== undefined) return { before: /^⇥*/u.exec(e.words)?.[0] ?? "", tab: at.tab };
  }
  return null;
}

/**
 * An entry's text, its page number apart: `label` the number its list gives, "" for none, and the heading's words.
 * With no old entry to go by, a tab follows a list's number and a typed one keeps its space. `own`: the starts of the
 * table's entries that are of a form of their own.
 */
export function parted(
  old: readonly OldEntry[],
  level: number,
  label: string,
  text: string,
  own: readonly Start[] = [],
): string {
  const whole = words(`${label} ${text}`);
  const same = old.find((e) => e.level === level && words(e.words) === whole);
  if (same !== undefined) return same.words.replace(/[\t\n]+/gu, " ");
  const as = started(own, level, label, text);
  if (as !== null) return as;
  if (label !== "") {
    const like = numberedAs(old, level, label) ?? { before: "", tab: true };
    return `${like.before}${label}${like.tab ? "⇥" : " "}${text}`;
  }
  const typed = starts(text).flatMap(({ lead }) => {
    const like = numberedAs(old, level, lead);
    return like === null ? [] : [{ ...like, lead }];
  });
  const at = typed.find((s) => s.tab);
  if (at !== undefined) return `${at.before}${at.lead}⇥${text.slice(at.lead.length + 1)}`;
  return `${typed[0]?.before ?? ""}${text}`;
}
