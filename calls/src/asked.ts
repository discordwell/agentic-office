// What a call as a whole asks that cannot be read, whatever the file's format: a program may be in no typed language.
import type { Refusal } from "./types.ts";

/** A character that no XML, and so no Word file and no workbook, can hold. */
const UNHELD = /[^\t\n\r\u{20}-\u{D7FF}\u{E000}-\u{FFFD}\u{10000}-\u{10FFFF}]/u;
const unheldSaid = (what: string, text: string): string =>
  `${what} holds a character that no such file can (U+${(UNHELD.exec(text)?.[0].codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}).`;

/** `breaks`: a `\v` in a text is a line break, as `read` gives one within a paragraph. */
export function callUnread(edits: unknown, options: unknown, breaks = false): Refusal | null {
  const refuse = (code: string, said: string): Refusal => ({ edit: null, code, said });
  if (!Array.isArray(edits)) return refuse("edits_unread", "`edits` is a list of edits.");
  const { author, books, now, tracked, limitMs } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if (typeof author !== "string" || (author.trim() === "" && tracked !== false))
    return refuse("author_missing", "`author` is the name that tracked changes and comments carry.");
  if (UNHELD.test(author)) return refuse("author_unread", unheldSaid("`author`", author));
  if (books !== undefined && !(typeof books === "object" && books !== null && Object.values(books).every((b) => b instanceof Uint8Array)))
    return refuse("books_unread", '`books` holds other workbooks by their file\'s name: { "Rates.xlsx": bytes }.');
  if (limitMs !== undefined && !(typeof limitMs === "number" && limitMs >= 0)) return refuse("limit_unread", "`limitMs` is a number of milliseconds.");
  if (now !== undefined && !(now instanceof Date && !Number.isNaN(now.getTime())))
    return refuse("date_unread", "`now` is a Date.");
  for (const [at, e] of edits.entries()) {
    if (typeof e !== "object" || e === null) return { edit: at, code: "edit_unread", said: "An edit is an object, as { line, text }." };
    const text = textsOf(e).map((t) => (breaks ? t.replaceAll("\v", "\n") : t)).find((t) => UNHELD.test(t));
    if (text !== undefined) return { edit: at, code: "text_unread", said: unheldSaid("The text", text) };
  }
  return null;
}

/** Every text an edit holds, its rows' and values' too, which lie no deeper than a value in a row of an edit. */
function textsOf(x: unknown, deep = 0): string[] {
  if (typeof x === "string") return [x];
  return typeof x === "object" && x !== null && !ArrayBuffer.isView(x) && deep < DEEPEST ? Object.values(x).flatMap((v) => textsOf(v, deep + 1)) : [];
}
const DEEPEST = 4;
