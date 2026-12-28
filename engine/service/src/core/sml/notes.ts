// Notes (ECMA-376 Part 1, the comments part) and threaded comments ([MS-XLSX] 2.6.207), with their people part. A
// threaded comment's cell also holds a legacy note that Excel writes for older readers; the reader keeps the
// threaded one and drops that copy.
import type { PartName, SheetKey } from "@agentic-office/types";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Note, NoteHead } from "./model.ts";
import { cellOf } from "./ranges.ts";
import { decodedLines, decodeXstring, stringItem } from "./strings.ts";
import { attr, isEl, kid, kids } from "./xml.ts";

export const THREADED = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

/** A person's name as its note's line shows it: a line break in it is a space, so that it does not end the line. */
export const nameOf = (name: string): string => name.replace(/\s*[\n\r]+\s*/gu, " ");

/** Which signs of a note's words are bold, as Excel makes a writer's name over them. */
const boldIn = (t: XmlTokens, text: number): boolean[] =>
  kids(t, text, "r").flatMap((r) => {
    const look = kid(t, r, "rPr");
    const b = look === undefined ? undefined : kid(t, look, "b");
    const isBold = b !== undefined && !/^(?:0|false)$/u.test(attr(t, b, "val") ?? "1");
    return Array.from({ length: kids(t, r, "t").reduce((n, x) => n + decodeXstring(textContent(t, x)).length, 0) }, () => isBold);
  });

/**
 * The names over a note's words, each on a line of its own with words under it. The first is its author's. One further
 * down is over an answer where it is bold with the line's break before it, as an answer is written, or bold and the name
 * of one of the sheet's authors: a heading in bold, and a name that somebody only quotes, are words of the note.
 */
function headsIn(text: string, author: string, bold: readonly boolean[], authors: ReadonlySet<string>): NoteHead[] {
  const heads: NoteHead[] = [];
  let at = 0;
  for (const line of text.split("\n")) {
    const from = at + line.length + 1;
    const name = nameOf(/^(\S(?:.*\S)?):\s*$/u.exec(line)?.[1] ?? "");
    const isBold = bold.length === text.length && bold.slice(at, at + name.length).every(Boolean);
    if (name !== "" && text.slice(from).trim() !== "" && (at === 0 ? name === author : isBold && (bold[at - 1] === true || authors.has(name)))) heads.push({ author: name, at, from });
    at = from;
  }
  return heads;
}

/** What each person wrote in a note, the first one first. */
export function remarksIn({ author, text, heads = [] }: Pick<Note, "author" | "text" | "heads">): readonly { readonly author: string; readonly text: string }[] {
  const [first] = heads;
  const all = first?.at === 0 ? heads : [{ author, at: 0, from: 0 }, ...heads];
  return all.map((h, k) => ({ author: h.author, text: text.slice(h.from, all[k + 1]?.at).replace(/\n$/u, "") }));
}

export function readComments(t: XmlTokens, part: PartName, sheet: SheetKey): Note[] {
  if (!isEl(t, t.root, "comments")) return [];
  const list = kid(t, t.root, "authors");
  const authors = list === undefined ? [] : kids(t, list, "author").map((a) => nameOf(decodedLines(textContent(t, a))));
  const known = new Set(authors);
  const comments = kid(t, t.root, "commentList");
  return (comments === undefined ? [] : kids(t, comments, "comment")).flatMap((c): Note[] => {
    const at = cellOf(attr(t, c, "ref")?.split(":")[0]);
    if (at === null) return [];
    const el = kid(t, c, "text");
    const author = authors[Number(attr(t, c, "authorId") ?? "0")] ?? "";
    const text = el === undefined ? "" : stringItem(t, el).text;
    const heads = el === undefined || !text.includes(":\n") ? [] : headsIn(text, author, boldIn(t, el), known);
    return [
      {
        at: { sheet, ...at },
        author,
        date: "",
        text,
        ...(heads.length === 0 ? {} : { heads }),
        threaded: false,
        part,
      },
    ];
  });
}

export function readPersons(t: XmlTokens): Map<string, string> {
  const out = new Map<string, string>();
  if (!isEl(t, t.root, "personList", THREADED)) return out;
  for (const p of kids(t, t.root, "person", THREADED)) {
    const id = attr(t, p, "id");
    if (id !== undefined) out.set(id, nameOf(attr(t, p, "displayName") ?? ""));
  }
  return out;
}

export function readThreaded(
  t: XmlTokens,
  part: PartName,
  sheet: SheetKey,
  persons: ReadonlyMap<string, string>,
): Note[] {
  if (!isEl(t, t.root, "ThreadedComments", THREADED)) return [];
  // A comment comes before its answers, in whatever order the file has them.
  const all = kids(t, t.root, "threadedComment", THREADED);
  const isAnswer = (c: number): boolean => attr(t, c, "parentId") !== undefined;
  return [...all.filter((c) => !isAnswer(c)), ...all.filter(isAnswer)].flatMap((c): Note[] => {
    const at = cellOf(attr(t, c, "ref")?.split(":")[0]);
    if (at === null) return [];
    const text = kid(t, c, "text", THREADED);
    return [
      {
        at: { sheet, ...at },
        author: persons.get(attr(t, c, "personId") ?? "") ?? "",
        date: attr(t, c, "dT") ?? "",
        text: text === undefined ? "" : decodedLines(textContent(t, text)),
        threaded: true,
        part,
      },
    ];
  });
}

/** The sheet's notes: threaded comments, and the legacy notes of cells that hold none. */
export function mergeNotes(legacy: readonly Note[], threaded: readonly Note[]): Note[] {
  const held = new Set(threaded.map((n) => `${n.at.row}:${n.at.col}`));
  return [...threaded, ...legacy.filter((n) => !held.has(`${n.at.row}:${n.at.col}`))];
}
