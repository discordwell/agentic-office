// A document written anew from a Word file that lay there when the request came: one that has the figures of that file's
// text, but not those that stand in its footnotes and endnotes alone. Who reads a Word file by a script sees its text
// and no note of it, and so writes the new one without a word of them; nor does it see that the pages are numbered.
import { figuresIn } from "@agentic-office/service/ao";
import { cut, listed, pageLine, unnumbered, wordLines, wordRead, type Finding, type TypedPage } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { Copy } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import type { Reader } from "./made-from.ts";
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
}
function sourceOf(path: string): Source | null {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing"]);
  if (!read.ok) return null;
  const parts = wordLines.parts(wordRead(read.doc));
  const linesOf = (isNote: boolean): string[] => parts.filter((p) => NOTES.test(p.name) === isNote).flatMap((p) => p.lines.map((l) => l.said));
  return { body: figuresOf(linesOf(false)), notes: linesOf(true), page: pageLine(read.doc) };
}

/** Whether a Word file of more than a page numbers none of its pages. */
function isUnnumbered(file: string): boolean {
  const read = openPackage(bytesOf(file), DEFAULT_LIMITS, ["wordprocessing"]);
  return read.ok && unnumbered(read.doc);
}

/** `kept`: the copy of each document that lay there, by its path; `from`: those that `file` is held against, which says what is gone. */
export async function leftOut(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string, reader: Reader): Promise<Finding[]> {
  if (kept.has(file) || kindOf(file) === "workbook") return [];
  const sources = [...kept].filter(([was, path]) => kindOf(was) === "docx" && !from.some((c) => c.path === path)).slice(0, SOURCES);
  const out: Finding[] = [];
  const isBare = once(() => isUnnumbered(file));
  for (const [was, path] of sources) {
    const source = sourceOf(path);
    const page = kindOf(file) === "docx" ? (source?.page ?? null) : null;
    if (source === null || (source.notes.length === 0 && page === null) || source.body.size < FIGURES) continue;
    const has = figuresOf((await reader.reads(file)).split("\n"));
    if ([...source.body.keys()].filter((n) => has.has(n)).length < NEARLY_ALL * source.body.size) continue;
    if (page !== null && !out.some((f) => f.key === "pages not numbered") && isBare())
      out.push({
        ...{ key: "pages not numbered", at: "the file", rank: 2 },
        seen: `its pages bear no number, where those of "${nameOf(was)}", whose figures it has, bear one at the ${page.at === "header" ? "head" : "foot"}${page.words === "" ? "" : `: "${cut(page.words)}"`}`,
        fix: `Number its pages too, by a PAGE field in its ${page.at}, or say in your reply that they are not numbered`,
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
