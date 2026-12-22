// What a check looks for, part by part: each is found by itself, so a check that its call's limit cuts says what it
// found and which parts it did not come to.
import type { Finding } from "@agentic-office/service/ao/check";

/** What a file is, as the check takes it apart. */
export type FileKind = "workbook" | "docx" | "pptx" | "pdf";

/** The parts of a check of each kind of file, in the order they are looked for, as the answer names one it did not come to. */
export const PARTS: Readonly<Record<FileKind, readonly string[]>> = {
  workbook: ["what is gone or typed over", "errors, charts and ranges that leave rows out", "the values its formulas hold", "words and figures the change left as they were"],
  docx: ["what is gone, the contents list, the references and the looks", "words and figures the change left as they were", "where its pages end"],
  pptx: ["what is gone from the slides", "how the slides show", "words and figures the change left as they were"],
  pdf: ["what is gone, the answers and the pages", "answers the change left as they were"],
};

/** What one part finds; null where it did not come to an end. */
export type Part = () => Promise<readonly Finding[] | null> | readonly Finding[] | null;

/** One part done: its number in PARTS, and what it found. */
export interface Done {
  readonly part: number;
  readonly found: readonly Finding[] | null;
}

/** The value of `make`, made once, at its first use: what several parts read. */
export function once<T>(make: () => T): () => T {
  let made: { readonly value: T } | null = null;
  return () => (made ??= { value: make() }).value;
}
