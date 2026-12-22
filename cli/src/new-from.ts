// ao new <file> --from <source>...: which maker takes the sources, by what they are and by the file asked for.
import { statSync } from "node:fs";
import { newBookFromPdf } from "./book-from-pdf.ts";
import { splitFrom } from "./from-arg.ts";
import { holdsList, newFromList } from "./new-from-list.ts";
import { newFromOld } from "./new-from-old.ts";
import { newList } from "./new-list.ts";
import { isList, oldFile } from "./old-forms.ts";
import { pdfNew } from "./pdf/new.ts";
import type { Asked, Said } from "./verbs.ts";
import { newFromPdf } from "./word-from-pdf.ts";
import { isWordFile, newJoined } from "./word-joined.ts";

export async function newFrom(file: string, from: readonly string[], like: string | null, asked: Asked, env: NodeJS.ProcessEnv): Promise<Said> {
  const paths = from.map((f) => splitFrom(f).path);
  const folder = paths.find((p) => statSync(p, { throwIfNoEntry: false })?.isDirectory() === true);
  if (folder !== undefined) return { exit: 2, text: `ao: ${folder} is a folder, and --from takes files. Nothing was made.` };
  if (/\.pdf$/iu.test(file)) return pdfNew(file, from, asked, env);
  if (isList(file)) return newList(file, from, like);
  const joins = /\.docx$/iu.test(file) && paths.length > 1 && paths.some(isWordFile);
  if (joins) return newJoined(file, paths, like, asked);
  const tables = /\.xlsx$/iu.test(file) && paths.some((p) => /\.pdf$/iu.test(p));
  const make = paths.some(holdsList) ? newFromList : paths.some((p) => oldFile(p) !== null) ? newFromOld : tables ? newBookFromPdf : newFromPdf;
  return make(file, from, like, asked, env);
}
