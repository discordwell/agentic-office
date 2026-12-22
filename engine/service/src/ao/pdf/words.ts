// The printed words of a PDF's pages as the agent left them in pages/NN.md: each line whose words differ from what the
// page prints, by the block of the page it prints, and in the folder's words what a save made of it: the words changed
// with the text round them, or why they were not, with what to write.
import type { PdfProjection } from "@agentic-office/contracts";
import type { AskedAnswer, AskedLine, WordsRefusal } from "../../core/pdf/words/index.ts";
import { kept } from "../../core/pdf/words/diff.ts";
import type { NewLine } from "../../core/pdf/print/index.ts";
import { NEW_FORMS, newLineOf } from "./new-lines.ts";

/** Whether a page's words may be changed in its file: a signature covers them, in a signed one. */
export const wordsEditable = (x: PdfProjection): boolean =>
  x.facts.writeMode === "append" && x.facts.signatures.length === 0;

/** A line of a page's file the save cannot take, and why with what to write. */
export interface WordsProblem {
  readonly path: string;
  readonly line: number;
  readonly why: string;
}
/** A changed line of a page's file. */
export interface WordsLine {
  readonly path: string;
  readonly line: number;
  readonly asked: AskedLine;
}
/** A line the agent put into a page's file. */
export interface FreshLine {
  readonly path: string;
  readonly line: number;
  readonly asked: NewLine;
}
export interface PageWordsDiff {
  readonly lines: readonly WordsLine[];
  readonly fresh: readonly FreshLine[];
  readonly problems: readonly WordsProblem[];
}

const BOX = /^\{[^}\s]+\} \(a black box /u;
/** What a page's file says of the page in a line of its own, and no page prints. */
const SAID = /^\((?:the form's \d+ fields here are in fields\.md|a scan: no text to read|no text)\)$/u;
/** Marks of a Word line's or a heading's, which a page would print. */
const MARKS = /\*\*|~~|<\/?[a-z]+>|^#+ /iu;
const bare = (l: string): string => l.replace(/\s+/gu, " ").trim();

const wordsIn = (l: string): string[] => (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(l) ? [...l.replace(/\s/gu, "")] : l.split(" "));
/** How much of two lines is the same, 0 to 1. */
function alike(a: string, b: string): number {
  const [x, y] = [wordsIn(a), wordsIn(b)];
  const left = [...y];
  const same = x.filter((w) => {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    return k >= 0;
  });
  return (2 * same.length) / Math.max(1, x.length + y.length);
}

/** Of a run of changed lines, the new one each old one is now, in order, as much alike as can be; -1 for one gone. */
function matched(was: readonly string[], now: readonly string[]): number[] {
  if (was.length === now.length) return was.map((_, k) => k);
  const best = Array.from({ length: was.length + 1 }, () => Array<number>(now.length + 1).fill(0));
  const at = (i: number, k: number): number => best[i]?.[k] ?? 0;
  // A line is likelier changed beyond likeness than gone where another stands in its place.
  const pair = (i: number, k: number): number => 0.01 + alike(was[i] ?? "", now[k] ?? "");
  for (let i = was.length - 1; i >= 0; i--)
    for (let k = now.length - 1; k >= 0; k--) {
      const row = best[i];
      if (row !== undefined) row[k] = Math.max(pair(i, k) + at(i + 1, k + 1), at(i + 1, k), at(i, k + 1));
    }
  const out: number[] = was.map(() => -1);
  for (let i = 0, k = 0; i < was.length && k < now.length;) {
    if (at(i, k) === pair(i, k) + at(i + 1, k + 1)) out[i++] = k++;
    else if (at(i, k) === at(i + 1, k)) i++;
    else k++;
  }
  return out;
}

/** A page's own line that says it prints nothing: any words in its place are new. */
const NONE = "(no text)";

/** For each line of `was` the line of `now` that stands for it, -1 for one gone; and the lines of `now` that are new. */
function paired(was: readonly string[], now: readonly string[]): { at: number[]; added: number[] } {
  const at = kept(was.map(bare), now.map(bare));
  for (let i = 0; i < was.length;) {
    if ((at[i] ?? -1) >= 0) {
      i++;
      continue;
    }
    let end = i;
    while (end < was.length && (at[end] ?? -1) < 0) end++;
    const from = Math.max(-1, ...at.slice(0, i)) + 1;
    const to = at[end] ?? now.length;
    const [old, fresh] = [
      Array.from({ length: end - i }, (_, k) => i + k).filter((k) => was[k] !== NONE && bare(was[k] ?? "") !== ""),
      Array.from({ length: to - from }, (_, k) => from + k).filter((k) => bare(now[k] ?? "") !== ""),
    ];
    matched(old.map((k) => bare(was[k] ?? "")), fresh.map((k) => bare(now[k] ?? ""))).forEach((k, n) => {
      const line = old[n];
      if (line !== undefined) at[line] = fresh[k] ?? -1;
    });
    i = end;
  }
  const used = new Set(at);
  return { at, added: now.flatMap((l, k) => (used.has(k) || bare(l) === "" ? [] : [k])) };
}

/** The new lines of a page's file, each with the block it follows, or the new line before it. */
function newLines(page: number, path: string, is: readonly string[], added: readonly number[], blockOf: ReadonlyMap<number, number>): { fresh: FreshLine[]; problems: WordsProblem[] } {
  const fresh: FreshLine[] = [];
  const problems: WordsProblem[] = [];
  const byLine = new Map<number, NewLine>();
  for (const k of added) {
    const read = newLineOf(is[k] ?? "");
    if ("unread" in read || read.text === "") {
      const what = "unread" in read ? `"${read.unread}" in its braces is nothing ao reads` : "it has no words";
      problems.push({ path, line: k + 1, why: `${what}: write a new line as ${NEW_FORMS}` });
      continue;
    }
    let up = k - 1;
    while (up >= 0 && !blockOf.has(up) && !byLine.has(up)) up--;
    const asked: NewLine = { page, under: blockOf.get(up) ?? byLine.get(up)?.under ?? null, after: byLine.get(up) ?? null, ...read };
    byLine.set(k, asked);
    fresh.push({ path, line: k + 1, asked });
  }
  return { fresh, problems };
}

/** What `now` changes of the file `path`, laid out as `laid` for page `page`. */
export function pageWordsDiff(path: string, page: number, laid: string, now: string): PageWordsDiff {
  const [was, is] = [laid.replace(/\n$/u, "").split("\n"), now.replace(/\r/gu, "").replace(/\n$/u, "").split("\n")];
  const { at, added } = paired(was, is);
  const first = 1 + was.slice(1).filter((l) => BOX.test(l)).length;
  const lines: WordsLine[] = [];
  const problems: WordsProblem[] = [];
  was.forEach((l, i) => {
    const k = at[i] ?? -1;
    const text = is[k] ?? "";
    if (bare(text) === bare(l) || l === NONE) return;
    const line = k < 0 ? Math.min(i + 1, is.length) : k + 1;
    if (i < first || SAID.test(l))
      problems.push({ path, line, why: `it is ao's own line about the page, which the page does not print: write it back as "${l}"` });
    else if (MARKS.test(text) && !MARKS.test(l))
      problems.push({ path, line, why: "a page's words take no marks, which it would print as they are: write the words alone, and they keep the look of those they replace" });
    else lines.push({ path, line, asked: { page, block: i - first, was: l, now: text } });
  });
  const blockOf = new Map(at.flatMap((k, i) => (k >= 0 && i >= first && !SAID.test(was[i] ?? "") ? [[k, i - first] as const] : [])));
  const news = newLines(page, path, is, added, blockOf);
  return { lines, fresh: news.fresh, problems: [...problems, ...news.problems] };
}

const quote = (s: string): string => `"${s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`}"`;
const LONGER = "For a text of another length, change the document the PDF was made from, or make a Word file of it";

/** Why a changed line was not written, and what to write. */
export function wordsWhy(r: WordsRefusal, name: string): string {
  const word = `(\`ao new "${name.replace(/\.pdf$/iu, "")}.docx" --from "${name}"\`)`;
  switch (r.why) {
    case "room":
      return `${quote(r.text)} has ${r.has} characters, and the line has room for about ${r.fits} there: write it shorter, as ao moves no words to another line. ${LONGER} ${word}`;
    case "letters":
      return `no font at hand draws ${r.missing.map((c) => `"${c}"`).join(", ")} there: write ${quote(r.text)} without ${r.missing.length === 1 ? "it" : "them"}`;
    case "cells":
      return `it has another number of cells or lines than the page prints, parted by " | " and " · ": keep each " | " and " · " where it stood, and change the words between them`;
    case "looks":
      return "its letters are of more than one size or height, and ao cannot tell which each new one takes: write as many letters as the word had";
    case "leftward":
      return "it holds words written from right to left, which ao does not change on a page: tell the user";
    case "slant":
      return "its words run at a slant, which ao does not change on a page: tell the user";
    case "scan":
      return "the page is a picture of its words with hidden text over it for a search, and ao changes no picture, so a reader would still see the old words: tell the user, and change them in the document that was scanned";
    case "attached":
      return `${{ line: "a line drawn under or through", colour: "a colour drawn behind", link: "a link over" }[r.kind]} these words would no longer fit them: write words as long as the old ones`;
    case "unread":
      return "the page draws these words in a way ao does not change (as shapes, or in a font it cannot read), so they stay: tell the user, and change them in the document the PDF was made from";
  }
}

/** The words round a changed one in the line as it reads now. */
function round(line: string, words: string): string {
  const text = bare(line);
  const at = text.indexOf(words);
  if (text.length <= 70 || at < 0) return text.length <= 70 ? text : `${text.slice(0, 69)}…`;
  const from = at < 28 ? 0 : text.indexOf(" ", at - 28) + 1;
  const end = text.lastIndexOf(" ", at + words.length + 28);
  const to = at + words.length + 28 >= text.length || end <= at + words.length ? text.length : end;
  return `${from > 0 ? "…" : ""}${text.slice(from, to)}${to < text.length ? "…" : ""}`;
}

/** What the page prints now of a line written: the words changed, and the text round the first of them. */
export function wordsNow(a: Extract<AskedAnswer, { readonly done: unknown }>): string {
  const said = a.done.map((w) =>
    w.now === "" ? `${quote(w.was)} is gone` : w.was === "" ? `${quote(w.now)} is put in` : `${quote(w.was)} is ${quote(w.now)} now`,
  );
  const first = a.done[0]?.now ?? "";
  return `${said.join(", ")}: "${round(a.now, first)}"`;
}
