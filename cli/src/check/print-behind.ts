// The PDF of a Word file or a deck that stands beside it under its name, "Refit.pdf" by "Refit.docx", and that the turn
// left as it was: it says what the document said before, and is what many a person sends. Silent for one that the reply
// speaks of, one that somebody signed, which stands as a record, and one that is not of the document as it was.
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { basename, dirname, extname, join } from "node:path";
import { copiesOf, keptIn, linesIn } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";
import { isOfOld, Reader } from "./made-from.ts";

/** Documents looked at so, and how large each may be, in bytes: a person waits for the turn's end. */
const [FILES, LARGE] = [4, 10_000_000];
const isSigned = (pdf: string): boolean => readFileSync(pdf).includes("/ByteRange");
const speaksOfIt = (reply: string): boolean => /(?<![\p{L}\p{N}])pdfs?(?![\p{L}\p{N}])/iu.test(reply);

/** The PDFs beside `file` under its name. */
function printsOf(file: string): string[] {
  const own = basename(file, extname(file)).toLowerCase();
  return readdirSync(dirname(file)).filter((f) => f.toLowerCase() === `${own}.pdf`).map((f) => join(dirname(file), f));
}

export interface Behind {
  readonly pdf: string;
  readonly file: string;
}

/** Each such PDF beside a document that the request of session `id` changed. */
export async function printsBehind(id: string, reply: string, env: NodeJS.ProcessEnv): Promise<Behind[]> {
  const dir = copiesOf(id, env);
  if (dir === null || speaksOfIt(reply)) return [];
  const [kept, changed] = [keptIn(dir), linesIn(join(dir, "changed"))];
  const pairs = changed
    .filter((f) => kept.has(f) && existsSync(f) && (kindOf(f) === "docx" || kindOf(f) === "pptx"))
    .flatMap((file) => printsOf(file).map((pdf) => ({ pdf, file })))
    .filter(({ pdf, file }) => !changed.includes(pdf) && [pdf, file].every((f) => statSync(f).size <= LARGE) && !isSigned(pdf))
    .slice(0, FILES);
  if (pairs.length === 0) return [];
  const reader = new Reader(env);
  try {
    const out: Behind[] = [];
    for (const { pdf, file } of pairs) if (await isOfOld(pdf, kept.get(file) ?? file, file, reader)) out.push({ pdf, file });
    return out;
  } finally {
    await reader.close();
  }
}

/** What is said of one as the turn ends. */
export const behindLine = (pdf: string, file: string): string => `"${pdf}" still says what "${file}" said before this turn. Make it anew from the file as it is now, or say in your reply that it stands as it was.`;
/** What waits of one for the next request. */
export const behindSince = (pdf: string, file: string): string => `"${pdf}" still says what "${file}" said before your last turn changed it, and your reply did not say so. Tell the person, or make it anew if this request is about it.`;
