// The files of an older or a neighbouring form that ao does not lay out as they are, and the file of today's form it
// makes from each: what `ao new --from` takes, and what every other command says of such a file.
import { existsSync } from "node:fs";
import { extname } from "node:path";

export interface OldFile {
  /** What a person calls it: "a Word 97 to 2003 file". */
  readonly what: string;
  /** The ending of the file ao makes from it. */
  readonly to: ".docx" | ".xlsx";
  /** The program that opens it, which saves a copy without its password. */
  readonly program: "Word" | "Excel" | "LibreOffice" | "Word or LibreOffice";
}

const OLD: Readonly<Record<string, OldFile>> = {
  ".doc": { what: "a Word 97 to 2003 file", to: ".docx", program: "Word" },
  ".rtf": { what: "a Rich Text file", to: ".docx", program: "Word or LibreOffice" },
  ".odt": { what: "an OpenDocument text", to: ".docx", program: "LibreOffice" },
  ".xls": { what: "an Excel 97 to 2003 workbook", to: ".xlsx", program: "Excel" },
  ".ods": { what: "an OpenDocument spreadsheet", to: ".xlsx", program: "LibreOffice" },
};
export const MADE: Readonly<Record<OldFile["to"], string>> = { ".docx": "a Word file", ".xlsx": "a workbook" };

/** What an old file is by its name's ending, or null for any other. */
export function oldFile(path: string): OldFile | null {
  const ending = extname(path).toLowerCase();
  return Object.hasOwn(OLD, ending) ? (OLD[ending] ?? null) : null;
}

/** The line that makes the file of today's form beside the old one, under the first name that is free there. */
export function makeLine(path: string, old: OldFile): string {
  const stem = path.slice(0, path.length - extname(path).length);
  let made = `${stem}${old.to}`;
  for (let n = 2; existsSync(made); n++) made = `${stem} ${n}${old.to}`;
  return `ao new "${made}" --from "${path}"`;
}

/** What a command that lays out, saves or draws files says of an old one, or null for a file that is none. */
export function oldRefused(path: string): string | null {
  const old = oldFile(path);
  if (old === null) return null;
  if (!existsSync(path)) return `ao: no file ${path}`;
  return `ao: ${path} is ${old.what}, which ao does not lay out or change. Make ${MADE[old.to]} from it, which leaves it as it is, and work in that: ${makeLine(path, old)}`;
}
