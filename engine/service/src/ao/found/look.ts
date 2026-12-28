// What the rules of ao check that need nothing but the two files look at, and how they are run: each finds one kind of
// thing that a change lost, broke or left behind, in a file of its own (<kind>-<what>.ts), and is one line in its kind's
// list (rules.ts).
import { setImmediate as turned } from "node:timers/promises";
import type { OpenDocument } from "@agentic-office/contracts";
import type { StaleWorked } from "../../core/calc/index.ts";
import type { BookRead, DeckRead, Finding, PdfRead } from "../check/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "../xlsx/index.ts";

/** What a file is, as the check takes it apart. */
export type FileKind = "workbook" | "docx" | "pptx" | "pdf";

/** The value of `make`, made once, at its first use: what several rules read. */
export function once<T>(make: () => T): () => T {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
}

/** What a rule looks at: the file as it is, and as it was, null where that is not known. */
export interface Look<R> {
  readonly was: R | null;
  readonly now: R;
  readonly bytes: { readonly was: Uint8Array | null; readonly now: Uint8Array };
}
export type WordLook = Look<OpenDocument>;
export interface BookLook extends Look<BookRead> {
  /** The change as the edits that would make it, found once for all that ask. */
  readonly edits: () => readonly SheetEdit[];
  /** The values its formulas come to where the file holds none or a stale one, worked out once for all that ask. */
  readonly worked: () => Promise<StaleWorked>;
  readonly beside: Beside;
}
/** What lies with a workbook, for who has more than the two files. */
export interface Beside {
  /** Lists (.csv, .tsv) that its values may come from. */
  readonly lists: () => readonly { readonly name: string; readonly bytes: Uint8Array }[];
  /** Other workbooks that were given with it, which show how their owner does things. */
  readonly books: () => readonly WorkbookModel[];
  /** Whether it was made just now, and what is typed in it is nobody's of before. */
  readonly isNew: () => boolean;
}
export const NOTHING_BESIDE: Beside = { lists: () => [], books: () => [], isNew: () => false };
export type PdfLook = Look<PdfRead>;
export interface DeckLook extends Look<DeckRead> {
  /** By its name it is one to fill in: a prompt or an empty place in it is what it is for. */
  readonly toFill: boolean;
}
export type Finder<L> = (at: L) => readonly Finding[] | Promise<readonly Finding[]>;

/** What `find` says of the file as it is and does not say, under the same key, of the file as it was. */
export function fresh<R>({ was, now }: Look<R>, find: (read: R) => readonly Finding[]): Finding[] {
  const had = new Set(was === null ? [] : find(was).map((f) => f.key));
  return find(now).filter((f) => !had.has(f.key));
}

/** What the rules say, in their order. One that fails is given to `failed`, and the others go on. */
export async function foundBy<L>(finders: readonly Finder<L>[], at: L, failed: (rule: string, error: unknown) => void): Promise<Finding[]> {
  const said = async (find: Finder<L>): Promise<readonly Finding[]> => {
    try {
      return await find(at);
    } catch (error) {
      failed(find.name, error);
      return [];
    }
  };
  const found: Promise<readonly Finding[]>[] = [];
  for (const find of finders) {
    found.push(said(find));
    // What was begun beside them, a workbook's engine or a program that draws pages, is heard between one and the next.
    await turned();
  }
  return (await Promise.all(found)).flat();
}

/** A text and its place. */
export interface Placed {
  readonly at: string;
  readonly text: string;
}
/** A line of the body as a page's checks have it: its anchor and words, and for a table's row, its table. */
export interface BodyLine {
  readonly anchor: string;
  readonly words: string;
  readonly row?: { readonly table: string };
  /** A ⟦table⟧ line. */
  readonly table?: object;
}
