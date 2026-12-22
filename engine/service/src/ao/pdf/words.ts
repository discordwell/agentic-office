// The printed words of a PDF's pages as the agent left them in pages/NN.md: each line whose words differ from what the
// page prints, by the block of the page it prints, and in the folder's words what a save made of it: the words changed
// with the text round them, or why they were not, with what to write.
import type { PdfProjection } from "@agentic-office/contracts";
import type { AskedAnswer, AskedLine, WordsRefusal } from "../../core/pdf/words/index.ts";
import { kept } from "../../core/pdf/words/diff.ts";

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
export interface PageWordsDiff {
  readonly lines: readonly WordsLine[];
  readonly problems: readonly WordsProblem[];
}

const BOX = /^\{[^}\s]+\} \(a black box /u;
/** What a page's file says of the page in a line of its own, and no page prints. */
const SAID = /^\((?:the form's \d+ fields here are in fields\.md|a scan: no text to read|no text)\)$/u;
/** Marks of a Word line's or a heading's, which a page would print. */
const MARKS = /\*\*|~~|<\/?[a-z]+>|^#+ /iu;
const bare = (l: string): string => l.replace(/\s+/gu, " ").trim();

/** For each line of `was` the line of `now` that stands for it: the same, or in a run of changed ones the next; -1 gone. */
function paired(was: readonly string[], now: readonly string[]): { at: number[]; added: number[] } {
  const at = kept(was.map(bare), now.map(bare));
  const taken = new Set(at.filter((k) => k >= 0));
  let from = 0;
  at.forEach((k, i) => {
    if (k >= 0) {
      from = k + 1;
      return;
    }
    if (from < now.length && !taken.has(from)) at[i] = from++;
  });
  const used = new Set(at);
  return { at, added: now.flatMap((l, k) => (used.has(k) || bare(l) === "" ? [] : [k])) };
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
    if (bare(text) === bare(l)) return;
    const line = k < 0 ? Math.min(i + 1, is.length) : k + 1;
    if (i < first || SAID.test(l))
      problems.push({ path, line, why: `it is ao's own line about the page, which the page does not print: write it back as "${l}"` });
    else if (MARKS.test(text) && !MARKS.test(l))
      problems.push({ path, line, why: "a page's words take no marks, which it would print as they are: write the words alone, and they keep the look of those they replace" });
    else lines.push({ path, line, asked: { page, block: i - first, was: l, now: text } });
  });
  for (const k of added)
    problems.push({
      path,
      line: k + 1,
      why: "the page prints no line there, and ao changes words the page prints and adds no line of them: take it out, and write a new text as a printed note in notes.md (`printed on page 3, 40% down: text`)",
    });
  return { lines, problems };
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
