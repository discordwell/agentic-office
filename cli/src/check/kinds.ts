// The kinds of file ao check takes, by their names, and their bytes.
import { closeSync, openSync, readFileSync } from "node:fs";
import { xmlSize } from "@agentic-office/service/core";
import type { FileKind } from "@agentic-office/service/ao/found";

export const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));

/** Whether a document is there and may be read. One shut to this user is passed over, so that the others are looked at. */
export function canRead(path: string): boolean {
  try {
    closeSync(openSync(path, "r"));
    return true;
  } catch {
    return false;
  }
}

/** The names of each kind, with macros or none, a template or a slide show too, as plugin/hooks looks for them. */
const NAMES: readonly (readonly [RegExp, FileKind])[] = [
  [/\.do[ct][xm]$/iu, "docx"],
  [/\.xl[st][xm]$/iu, "workbook"],
  [/\.p[po][ts][xm]$/iu, "pptx"],
  [/\.pdf$/iu, "pdf"],
];

/** What a file is by its name; null for one no check takes. */
export const kindOf = (path: string): FileKind | null => NAMES.find(([name]) => name.test(path))?.[1] ?? null;

/** The most bytes of a small file, of an office file's XML and of a PDF's own: ao looks at two of them in a second or so. */
const SMALL: Readonly<Record<FileKind, number>> = { docx: 1_300_000, pptx: 300_000, workbook: 300_000, pdf: 150_000 };

/** Whether ao looks at this file sooner than another process of its own would start. One that is no archive is no work either. */
export function isSmall(path: string): boolean {
  const kind = kindOf(path);
  if (kind === null) return false;
  const bytes = bytesOf(path);
  return (kind === "pdf" ? bytes.length : (xmlSize(bytes) ?? 0)) <= SMALL[kind];
}
