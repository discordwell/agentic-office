// A workbook with sheets of others that lay there when the request came: what their figures show as here and there.
import { borrowedLooks, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage, packagePart, packageParts } from "@agentic-office/service/core";
import type { Copy } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import { readBook } from "@agentic-office/service/ao/found";

/** So many other workbooks are read. */
const BOOKS = 6;

const bookAt = (path: string): BookRead[] => {
  const read = readBook(bytesOf(path));
  return typeof read === "string" ? [] : [read];
};
/** The names of a workbook's sheets, by its first part alone: a large one takes a second to read whole. */
function sheetsIn(path: string): string[] {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!read.ok) return [];
  const main = packageParts(read.doc).find((p) => /\/workbook\d*\.xml$/iu.test(p.name));
  const text = main === undefined ? "" : (packagePart(read.doc, main.name)?.xml?.text ?? "");
  return [...text.matchAll(/<(?:\w+:)?sheet\s[^>]*?\bname="([^"]*)"/gu)].map((m) => m[1] ?? "");
}

/** `from`: what the workbook was made from; `kept`: the copy of each document that lay there, by its path. */
export function broughtSheets(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string): Finding[] {
  if (kindOf(file) !== "workbook") return [];
  // What it was made from alone, it is held against as it is.
  const own = from.length === 1 ? from[0] : undefined;
  const others = [...kept].filter(([was, at]) => kindOf(was) === "workbook" && at !== own?.path).slice(0, BOOKS);
  if (others.length === 0) return [];
  const had = own === undefined ? null : new Set(sheetsIn(own.path));
  if (had !== null && sheetsIn(file).every((s) => had.has(s))) return [];
  const [now] = bookAt(file);
  if (now === undefined) return [];
  const books = from.map((c) => ({ path: c.path, book: bookAt(c.path) }));
  return others.flatMap(([was, at]) => bookAt(at).flatMap((book) => borrowedLooks(book, now, books.flatMap((o) => (o.path === at ? [] : o.book)), nameOf(was))));
}
