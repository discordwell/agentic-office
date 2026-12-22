// The kinds of file ao check takes, by their names, and their bytes.
import { readFileSync } from "node:fs";
import type { FileKind } from "./parts.ts";

export const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));

/** What a file is by its name; null for one no check takes. */
export const kindOf = (path: string): FileKind | null =>
  /\.xls[xm]$/iu.test(path) ? "workbook" : ((/\.(docx|pptx|pdf)$/iu.exec(path)?.[1]?.toLowerCase() as FileKind | undefined) ?? null);
