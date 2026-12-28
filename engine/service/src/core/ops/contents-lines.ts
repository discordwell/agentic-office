// What an update of a table of contents does to each of its paragraphs, so that its tracked changes show what changed
// and no more: an entry that stays is left as it is, one whose number, page or words changed has those struck and
// written, one whose heading went is struck, and one of a new heading is a paragraph of its own. The field begins in
// its first paragraph and ends in its last, which therefore stay: where one of them holds an entry, it always holds the
// first or the last, struck and written anew in place where that is of another heading.
import { entryText, type Entry } from "../contents/entries.ts";
import type { OldEntry, TocField } from "../contents/fields.ts";
import { inOrder } from "../contents/kept-pages.ts";
import { unnumbered } from "../contents/parted.ts";
import type { WPara } from "../wml/index.ts";
import { wordRegions, type Region } from "./diff.ts";

/** A rebuilt paragraph: its properties' children and its runs, as the part writes them. */
export interface NewPara {
  readonly pPr: string;
  readonly runs: string;
}

export type Line =
  | { readonly k: "kept" | "gone"; readonly para: WPara }
  | { readonly k: "edited"; readonly para: WPara; readonly regions: readonly Region[] }
  /** Its page number alone, in the field that shows it, where it `was` another. */
  | { readonly k: "paged"; readonly para: WPara; readonly was: string; readonly page: string }
  /** Its entry struck and another written in its place; `pPr` null where that is of the same level. */
  | { readonly k: "retyped"; readonly para: WPara; readonly runs: string; readonly pPr: string | null }
  | ({ readonly k: "new" } & NewPara);

const key = (level: number | null, shown: string): string => `${level ?? ""}|${unnumbered(shown)}`;

/** Whether two entries are one renamed: half the words of the longer are in the other, or all of the shorter's. */
function renamed(a: string, b: string): boolean {
  const [x, y] = [a, b].map((e) => unnumbered(e).toLowerCase().split(" "));
  if (x === undefined || y === undefined) return false;
  const both = x.filter((w) => y.includes(w)).length;
  return both * 2 >= Math.max(x.length, y.length) || both === Math.min(x.length, y.length);
}

/** For each wanted entry the old one it takes the place of, by index, or null: of its heading, else of one renamed. */
function partners(
  olds: readonly OldEntry[],
  news: readonly Entry[],
  leads: (old: OldEntry, e: Entry) => boolean,
): (number | null)[] {
  const out = news.map((): number | null => null);
  const pairs = inOrder(
    olds.map((e) => key(e.level, e.words)),
    news.map((e) => key(e.level, e.words)),
  );
  let [i, j] = [0, 0];
  for (const [a, b] of [...pairs, [olds.length, news.length] as const]) {
    for (; j < b; j++) {
      const e = news[j];
      const at = olds.findIndex(
        (o, k) => k >= i && k < a && e !== undefined && o.level === e.level && renamed(o.words, e.words),
      );
      if (at < 0) continue;
      out[j] = at;
      i = at + 1;
    }
    if (b < news.length) out[b] = a;
    [i, j] = [a + 1, b + 1];
  }
  return out.map((o, k) => {
    const [old, e] = [olds[o ?? -1], news[k]];
    return old !== undefined && e !== undefined && leads(old, e) ? o : null;
  });
}

/** `made` with wanted entry `k` given old entry `o`, which no other then has. */
const given = (made: readonly (number | null)[], k: number, o: number): (number | null)[] =>
  made.map((x, i) => (i === k ? o : x === o ? null : x));

/** The regions of an entry's text that change, its words and its page number apart. */
function changes(old: OldEntry, e: Entry): Region[] {
  const from = old.words.length + 1;
  const page = { from, to: from + old.page.length, text: e.page };
  return [...wordRegions(old.words, 0, e.words, true), ...(old.page === e.page ? [] : [page])];
}

/** The field's paragraphs where nothing but page numbers differ, `inField` telling which entries show theirs in a field; else null. */
export function pagedLines(f: TocField, news: readonly Entry[], inField: (old: OldEntry) => boolean): Line[] | null {
  const by = new Map(f.entries.map((old, k) => [old.para, [old, news[k]] as const] as const));
  if (news.length !== f.entries.length || by.size !== news.length) return null;
  const same = [...by.values()].every(([old, e]) => e !== undefined && e.level === old.level && e.words === old.words && (e.page === old.page || (e.page !== "" && inField(old))));
  if (!same) return null;
  return f.paras.map((para): Line => {
    const [old, e] = by.get(para) ?? [];
    return old === undefined || e === undefined || old.page === e.page ? { k: "kept", para } : { k: "paged", para, was: old.page, page: e.page };
  });
}

/**
 * What becomes of the field's paragraphs, in order, `leads` telling whether an old entry leads to a wanted one's
 * heading, `inField` which of them take a page number alone in the field that shows it. Null where its first or last
 * paragraph cannot stay, or it shows no entry or is to show none.
 */
export function linesOf(
  f: TocField,
  news: readonly Entry[],
  leads: (old: OldEntry, e: Entry) => boolean,
  make: (e: Entry) => NewPara,
  inField: (old: OldEntry) => boolean,
): Line[] | null {
  const olds = f.entries;
  const end = olds.length - 1;
  if (olds.length === 0 || news.length === 0) return null;
  const opens = olds[0]?.para === f.paras[0];
  const closes = olds[end]?.para === f.paras.at(-1);
  if (opens && closes && (end === 0) !== (news.length === 1)) return null;
  const found = partners(olds, news, leads);
  const opened = opens ? given(found, 0, 0) : found;
  const made = closes ? given(opened, news.length - 1, end) : opened;

  const one = (old: OldEntry, e: Entry, k: number): Line => {
    const para = old.para;
    if (found[k] !== null && made[k] === found[k] && old.level === e.level && old.words === e.words && old.page !== e.page && e.page !== "" && inField(old)) return { k: "paged", para, was: old.page, page: e.page };
    const paged = (old.page === "") === (e.page === "");
    if (found[k] === null || made[k] !== found[k] || !paged) {
      const next = make(e);
      return { k: "retyped", para, runs: next.runs, pPr: old.level === e.level ? null : next.pPr };
    }
    const shown = old.page === "" ? old.words : `${old.words}⇥${old.page}`;
    return shown === entryText(e) ? { k: "kept", para } : { k: "edited", para, regions: changes(old, e) };
  };

  const entries = new Set(olds.map((o) => o.para));
  const out: Line[] = [];
  let at = 0;
  let waiting: Line[] = [];
  const pass = (stop: number): void => {
    for (; at < stop; at++) {
      const para = f.paras[at];
      if (para !== undefined) out.push({ k: entries.has(para) ? "gone" : "kept", para });
    }
    out.push(...waiting);
    waiting = [];
  };
  for (const [k, e] of news.entries()) {
    const old = olds[made[k] ?? -1];
    if (old === undefined) {
      waiting.push({ k: "new", ...make(e) });
      continue;
    }
    pass(f.paras.indexOf(old.para));
    out.push(one(old, e, k));
    at++;
  }
  pass(f.paras.findLastIndex((p) => entries.has(p)) + 1);
  for (const para of f.paras.slice(at)) out.push({ k: "kept", para });
  return out;
}
