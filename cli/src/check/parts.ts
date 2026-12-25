// What a check looks for, part by part: each is found by itself, so a check that its call's limit cuts says what it
// found and which parts it did not come to. A finder in a file of its own (<kind>-<what>.ts) is one line in its kind's
// FINDERS, which make up a part together.
import { setImmediate as turned } from "node:timers/promises";
import type { FileNames } from "@agentic-office/service/ao";
import type { BookRead, DeckRead, Finding, PdfRead } from "@agentic-office/service/ao/check";
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { OpenDocument } from "@agentic-office/contracts";
import type { StaleWorked } from "@agentic-office/service/core/calc";
import type { Limit } from "../limit.ts";
import type { DeckLaid } from "./deck-laid.ts";

/** What the file is called and was called, and where it lies. */
export interface Names extends FileNames {
  readonly file: string;
}

/** What a file is, as the check takes it apart. */
export type FileKind = "workbook" | "docx" | "pptx" | "pdf";

/** The parts of a check of each kind of file, in the order they are looked for, as the answer names one it did not come to. */
export const PARTS: Readonly<Record<FileKind, readonly string[]>> = {
  workbook: ["what is gone or typed over", "what else shows wrong", "errors, charts and ranges that leave rows out", "the values its formulas hold", "words and figures the change left as they were"],
  docx: ["what is gone, the contents list, the references and the looks", "what else shows wrong", "words and figures the change left as they were", "where its pages end"],
  pptx: ["what is gone from the slides", "what else shows wrong", "how the slides show", "words and figures the change left as they were"],
  pdf: ["what is gone, the answers and the pages", "what else shows wrong", "answers the change left as they were"],
};

/** How many of them, the first, are found without a page drawn. */
export const UNDRAWN: Readonly<Record<FileKind, number>> = { workbook: 5, docx: 3, pptx: 4, pdf: 3 };

/** Set in the environment of a check's own process: ALL where every part is waited for, FIRST where that ends it after the first few. */
export const CHECK_VAR = "AO_CHECK_APART";
const [ALL, FIRST] = ["all", "first"];
export const apartFor = (most: number): string => (most === Infinity ? ALL : FIRST);
/** Whether every part is waited for: only then is a page drawn before its part is come to. */
export const isWhole = (env: NodeJS.ProcessEnv): boolean => env[CHECK_VAR] === ALL;

/** What one part finds; null where it did not come to an end. */
export type Part = () => Promise<readonly Finding[] | null> | readonly Finding[] | null;

/** One part done: its number in PARTS, and what it found. */
export interface Done {
  readonly part: number;
  readonly found: readonly Finding[] | null;
  /** ao itself failed at it. */
  readonly failed?: true;
}

/** The value of `make`, made once, at its first use: what several parts read. */
export function once<T>(make: () => T): () => T {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
}

/** What a finder looks at: the file as it is, and as it was, null where that is not known. */
export interface Look<R> {
  readonly was: R | null;
  readonly now: R;
  readonly bytes: { readonly was: Uint8Array | null; readonly now: Uint8Array };
  readonly env: NodeJS.ProcessEnv;
  /** The call's: a finder that draws or works something out stops at it, and says nothing then. */
  readonly limit: Limit;
}
export type WordLook = Look<OpenDocument>;
export interface BookLook extends Look<BookRead> {
  /** The change as the edits that would make it, found once for all that ask. */
  readonly edits: () => readonly SheetEdit[];
  /** The values its formulas come to where the file holds none or a stale one, worked out once for all that ask. */
  readonly worked: () => Promise<StaleWorked>;
  /** Where it lies; null where nobody says it. */
  readonly file: string | null;
}
export type PdfLook = Look<PdfRead>;
export interface DeckLook extends Look<DeckRead> {
  /** By its name it is one to fill in: a prompt or an empty place in it is what it is for. */
  readonly toFill: boolean;
  /** The deck laid out and measured, once for all that ask; null where it cannot be. */
  readonly laid: () => Promise<DeckLaid | null>;
}
export type Finder<L> = (at: L) => readonly Finding[] | Promise<readonly Finding[]>;

/** What `find` says of the file as it is and does not say, under the same key, of the file as it was. */
export function fresh<R>({ was, now }: Look<R>, find: (read: R) => readonly Finding[]): Finding[] {
  const had = new Set(was === null ? [] : find(was).map((f) => f.key));
  return find(now).filter((f) => !had.has(f.key));
}

/** What the finders say, in their order. One that fails says so on standard error, and the others go on. */
export async function foundBy<L>(finders: readonly Finder<L>[], at: L): Promise<Finding[]> {
  const said = async (find: Finder<L>): Promise<readonly Finding[]> => {
    try {
      return await find(at);
    } catch (error) {
      console.error(`ao check: ${find.name} failed: ${String(error)}`);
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
