// Notes (ECMA-376 Part 1, the comments part) and threaded comments ([MS-XLSX] 2.6.207), with their people part. A
// threaded comment's cell also holds a legacy note that Excel writes for older readers; the reader keeps the
// threaded one and drops that copy.
import type { PartName, SheetKey } from "@agentic-office/types";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Note } from "./model.ts";
import { cellOf } from "./ranges.ts";
import { decodedLines, stringItem } from "./strings.ts";
import { attr, isEl, kid, kids } from "./xml.ts";

export const THREADED = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

/** A person's name as its note's line shows it: a line break in it is a space, so that it does not end the line. */
const nameOf = (name: string): string => name.replace(/\s*[\n\r]+\s*/gu, " ");

export function readComments(t: XmlTokens, part: PartName, sheet: SheetKey): Note[] {
  if (!isEl(t, t.root, "comments")) return [];
  const list = kid(t, t.root, "authors");
  const authors = list === undefined ? [] : kids(t, list, "author").map((a) => nameOf(decodedLines(textContent(t, a))));
  const comments = kid(t, t.root, "commentList");
  return (comments === undefined ? [] : kids(t, comments, "comment")).flatMap((c): Note[] => {
    const at = cellOf(attr(t, c, "ref")?.split(":")[0]);
    if (at === null) return [];
    const text = kid(t, c, "text");
    return [
      {
        at: { sheet, ...at },
        author: authors[Number(attr(t, c, "authorId") ?? "0")] ?? "",
        date: "",
        text: text === undefined ? "" : stringItem(t, text).text,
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
  return kids(t, t.root, "threadedComment", THREADED).flatMap((c): Note[] => {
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
