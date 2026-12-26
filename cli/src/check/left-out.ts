// A document written anew from a Word file that lay there when the request came: one that has the figures of that file's
// text, but not those that stand in its footnotes and endnotes alone. Who reads a Word file by a script sees its text
// and no note of it, and so writes the new one without a word of them; nor does it see that the pages are numbered, or
// that their header or footer says who may read them.
import { figuresIn } from "@agentic-office/service/ao";
import { cut, isOverPage, isUnnumbered, listed, pageLine, runningWords, wordLines, wordRead, type Finding, type TypedPage } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { Copy } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import type { Reader } from "./made-from.ts";
import { markIn } from "./marking.ts";
import { once } from "./parts.ts";

/** Word files that are read as what a new document was written from. */
const SOURCES = 6;
/** Different figures a text has at least, and the share of them that a document written from all of it has. */
const FIGURES = 10;
const NEARLY_ALL = 0.95;
/** Figures and notes that are named. */
const NAMED = 3;

const NOTES = /^the (?:foot|end)notes$/u;
/** The figures of two digits or more in some lines, by their digits, each as it is written first, in their order. */
function figuresOf(lines: readonly string[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const f of lines.flatMap((l) => figuresIn(l))) if (f.n.replace(/\D/gu, "").length > 1 && !out.has(f.n)) out.set(f.n, f.text.trim());
  return out;
}

interface Source {
  readonly body: ReadonlyMap<string, string>;
  readonly notes: readonly string[];
  readonly page: TypedPage | null;
  /** The word that says in a header or a footer who may read it; null for none. */
  readonly mark: TypedPage | null;
}
function sourceOf(path: string): Source | null {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing"]);
  if (!read.ok) return null;
  const parts = wordLines.parts(wordRead(read.doc));
  const linesOf = (isNote: boolean): string[] => parts.filter((p) => NOTES.test(p.name) === isNote).flatMap((p) => p.lines.map((l) => l.said));
  const [mark = null] = runningWords(read.doc).flatMap((l) => (markIn(l.words) ?? []).map((words): TypedPage => ({ ...l, words })));
  return { body: figuresOf(linesOf(false)), notes: linesOf(true), page: pageLine(read.doc), mark };
}

/** What stands at the head and the foot of a Word file's pages, where it takes more than one; null otherwise. */
function pagesOf(file: string): { readonly bare: boolean; readonly words: string } | null {
  const read = openPackage(bytesOf(file), DEFAULT_LIMITS, ["wordprocessing"]);
  return read.ok && isOverPage(read.doc) ? { bare: isUnnumbered(read.doc), words: runningWords(read.doc).map((l) => l.words).join("\n") } : null;
}
const endOf = (p: TypedPage): string => (p.at === "header" ? "head" : "foot");

/** `kept`: the copy of each document that lay there, by its path; `from`: those that `file` is held against, which says what is gone. */
export async function leftOut(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string, reader: Reader): Promise<Finding[]> {
  if (kept.has(file) || kindOf(file) === "workbook") return [];
  const sources = [...kept].filter(([was, path]) => kindOf(was) === "docx" && !from.some((c) => c.path === path)).slice(0, SOURCES);
  const out: Finding[] = [];
  const isPaper = kindOf(file) === "docx";
  const own = once(() => (isPaper ? pagesOf(file) : null));
  for (const [was, path] of sources) {
    const source = sourceOf(path);
    if (source === null || (source.notes.length === 0 && !(isPaper && (source.page ?? source.mark) !== null)) || source.body.size < FIGURES) continue;
    const text = await reader.reads(file);
    const has = figuresOf(text.split("\n"));
    if ([...source.body.keys()].filter((n) => has.has(n)).length < NEARLY_ALL * source.body.size) continue;
    const { page, mark } = source;
    if (page !== null && !out.some((f) => f.key === "pages not numbered") && own()?.bare === true)
      out.push({
        ...{ key: "pages not numbered", at: "the file", rank: 2 },
        seen: `its pages bear no number, where those of "${nameOf(was)}", whose figures it has, bear one at the ${endOf(page)}${page.words === "" ? "" : `: "${cut(page.words)}"`}`,
        fix: `Number its pages too, by a PAGE field in its ${page.at}, or say in your reply that they are not numbered`,
      });
    const pages = mark === null ? null : own();
    if (mark !== null && pages !== null && !`${text}\n${pages.words}`.toLowerCase().includes(mark.words.toLowerCase()))
      out.push({
        ...{ key: `mark left out ${was}`, at: "the file", rank: 2 },
        seen: `its pages do not say "${mark.words}", as those of "${nameOf(was)}", whose figures it has, do at the ${endOf(mark)}`,
        fix: `Put that word into its ${mark.at} too if the same people are to read it, or say in your reply that it is left out`,
      });
    const lacks = [...figuresOf(source.notes)].filter(([n]) => !source.body.has(n) && !has.has(n));
    if (lacks.length === 0) continue;
    const notes = source.notes.filter((l) => [...figuresOf([l]).keys()].some((n) => lacks.some(([m]) => m === n)));
    const figures = [...lacks.slice(0, NAMED).map(([, said]) => said), ...(lacks.length > NAMED ? [`${lacks.length - NAMED} more`] : [])];
    out.push({
      ...{ key: `notes left out ${was}`, at: "the text", rank: 1 },
      seen: `it has the figures of the text of "${nameOf(was)}", but not ${listed(figures)}, which stand${lacks.length === 1 ? "s" : ""} in that file's notes: ${listed(notes.slice(0, NAMED).map((l) => `"${cut(l)}"`))}`,
      fix: notes.length === 1 ? "Put in what that note says, or say in your reply that it is left out" : "Put in what those notes say, or say in your reply that they are left out",
    });
  }
  return out;
}
