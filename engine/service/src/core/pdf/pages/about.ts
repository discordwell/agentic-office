// What a new file made of other files' pages says of itself in its document properties: the title and the author of the
// first file, read from its /Info or its XMP. The file the pages are written into keeps its own.
import type { PagesFacts } from "@agentic-office/contracts";
import { pdfDict, pdfStr, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { readMeta } from "../read/meta.ts";

export type About = NonNullable<PagesFacts["about"]>;

const filled = (text: string | null): string | null => (text?.trim() ? text.trim() : null);

export function aboutOf(first: ObjectDoc): About {
  const { title, author } = readMeta(first);
  return { title: filled(title), author: filled(author) };
}

/** The new file's /Info; null for a file with neither. */
export function infoOf(about: About): PdfValue | null {
  const keys = [["Title", about.title] as const, ["Author", about.author] as const];
  const said = keys.flatMap(([k, v]) => (v === null ? [] : [[k, pdfStr(textBytes(v))] as const]));
  return said.length === 0 ? null : pdfDict(said);
}
