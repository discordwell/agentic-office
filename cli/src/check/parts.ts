// What a check looks for, part by part: each is found by itself, so a check that its call's limit cuts says what it
// found and which parts it did not come to. A finder in a file of its own (<kind>-<what>.ts) is one line in its kind's
// FINDERS, which make up a part together.
import type { FileNames } from "@agentic-office/service/ao";
import type { Finding } from "@agentic-office/service/ao/check";
import { foundBy as ruled, type BookLook as BookFiles, type DeckLook as DeckFiles, type FileKind, type Finder, type PdfLook as PdfFiles, type WordLook as WordFiles } from "@agentic-office/service/ao/found";
import type { Limit } from "../limit.ts";
import type { DeckLaid } from "./deck-laid.ts";

/** What the file is called and was called, and where it lies. */
export interface Names extends FileNames {
  readonly file: string;
}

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

/** What a rule of the command may use beside the two files: the machine, and the call's time, at whose end one that draws or works something out stops and says nothing. */
interface OnMachine {
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
}
export type WordLook = WordFiles & OnMachine;
export type BookLook = BookFiles & OnMachine;
export type PdfLook = PdfFiles & OnMachine;
export interface DeckLook extends DeckFiles, OnMachine {
  /** The deck laid out and measured, once for all that ask; null where it cannot be. */
  readonly laid: () => Promise<DeckLaid | null>;
}

/** What the rules say, in their order. One that fails says so on standard error, and the others go on. */
export const foundBy = <L>(finders: readonly Finder<L>[], at: L): Promise<Finding[]> =>
  ruled(finders, at, (rule, error) => console.error(`ao check: ${rule} failed: ${String(error)}`));
