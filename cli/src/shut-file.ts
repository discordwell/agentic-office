// A file that does not open, said in one line: what is wrong with it as a person would say it, and what makes it open.
// What its two ends show, an empty file, one cut short, one with a password, another program's file under this name, is
// told before anything reads it (cheap for a large file); what only reading it shows, when the open has failed.
import type { PackageRefusal } from "@agentic-office/contracts";
import { pathsOf } from "@agentic-office/host/state";
import { formOf, type OldForm } from "@agentic-office/service/ao/from-old";
import { Unopened } from "@agentic-office/service/core";
import { closeSync, existsSync, openSync, readFileSync, readSync, rmSync, statSync } from "node:fs";
import { basename, extname } from "node:path";
import type { Said } from "./verbs.ts";

interface Kind {
  readonly what: string;
  readonly program: string;
  /** What the program calls the form ao reads. */
  readonly saves: string;
}
const DECK: Kind = { what: "a deck", program: "PowerPoint", saves: "PowerPoint Presentation (.pptx)" };
const KINDS: readonly (readonly [RegExp, Kind])[] = [
  [/\.do[ct][xm]$/iu, { what: "a Word file", program: "Word", saves: "Word Document (.docx)" }],
  [/\.xl[st][xm]$/iu, { what: "a workbook", program: "Excel", saves: "Excel Workbook (.xlsx)" }],
  [/\.(?:pp[st]|pot)[xm]$/iu, DECK],
];
/** The files under another name: what each is, and the name's ending ao new --from makes a file of today's form from. */
const UNDER: Readonly<Partial<Record<OldForm, readonly [string, string]>>> = {
  doc: ["a Word 97 to 2003 file", ".doc"],
  xls: ["an Excel 97 to 2003 workbook", ".xls"],
  ppt: ["a PowerPoint 97 to 2003 deck", ".ppt"],
  rtf: ["a Rich Text file", ".rtf"],
  odt: ["an OpenDocument text", ".odt"],
  ods: ["an OpenDocument spreadsheet", ".ods"],
  odp: ["an OpenDocument presentation", ".odp"],
};
/** As far from its end as a zip's directory may close: the longest comment a zip has, and its record. */
const TAIL = 65_557;

const kindOf = (path: string): Kind | null => KINDS.find(([is]) => is.test(path))?.[1] ?? null;

/** Whether the file starts and ends as a zip does. */
function zipEnds(path: string, size: number): boolean {
  const fd = openSync(path, "r");
  try {
    const part = (from: number, length: number): string => {
      const b = Buffer.alloc(Math.min(length, size));
      readSync(fd, b, 0, b.length, from);
      return b.toString("latin1");
    };
    return part(0, 4) === "PK\u0003\u0004" && part(Math.max(0, size - TAIL), TAIL).includes("PK\u0005\u0006");
  } finally {
    closeSync(fd);
  }
}

const AGAIN = "Ask for it again, or for another copy";
const locked = (k: Kind): string =>
  `opens only with a password, and ao opens no such file. Open it in ${k.program}, save a copy without the password, and give ao that copy`;

/** What an Office file that does not open is, "is cut short, …", where its bytes at both ends show it; null for one that may open, and for any other file. */
export function shutFile(path: string): string | null {
  const [name, k] = [basename(path), kindOf(path)];
  if (k === null || !existsSync(path)) return null;
  const file = statSync(path);
  if (!file.isFile()) return null;
  if (file.size === 0) return `is empty, 0 bytes: there is no document in it. ${AGAIN}`;
  if (zipEnds(path, file.size)) return null;
  const bytes = new Uint8Array(readFileSync(path));
  const form = formOf(bytes);
  if (form === "locked") return locked(k);
  if (form === "office") return `is cut short, as a download that stopped leaves a file: its end is missing, and with it the list of what it holds. ${AGAIN}`;
  const [is, ending] = UNDER[form] ?? [];
  if (is !== undefined && ending !== undefined)
    return `is ${is}, though its name says ${extname(name)}. Name it ${name.slice(0, -extname(name).length)}${ending}, and ao new --from makes ${k.what} from it`;
  const not = `is not ${k.what}, though its name says so`;
  if (Buffer.from(bytes.subarray(0, 5)).toString("latin1") === "%PDF-") return `${not}: it is a PDF, which opens under a name that ends in .pdf`;
  return `${not}: ${form === "written" ? "it holds plain text, as a web page or an error message saved in its place does" : "it is damaged, or another program's file"}. ${AGAIN}`;
}

/** The same of one whose ends are whole, as reading it told. */
export function shutBy(path: string, r: PackageRefusal): string {
  const k = kindOf(path) ?? DECK;
  const saved = `open it in ${k.program} or LibreOffice, save it as ${k.saves}, and give ao that copy`;
  if (r.reason === "encrypted") return locked(k);
  if (r.reason === "strict_presentation") return `is a Strict Open XML file, a form ao does not read: ${saved}`;
  if (r.reason === "zip64_unsupported") return `is packed as files over 4 GB are (ZIP64), a form ao does not read: ${saved}`;
  if (r.reason === "too_large" || r.reason === "ratio_exceeded") return `is larger than ao opens: ${r.detail}`;
  if (r.reason === "unsupported_main_part") return `is not ${k.what}, though its name says so: ${r.detail}`;
  return `is damaged: ${r.detail}. ${k.program} may still mend it: ${saved}, or ask for it again`;
}

/** The verbs a file that does not open is told to, and not left to what the read of it throws. */
const READS: ReadonlySet<string> = new Set(["open", "look"]);

/** A file whose ends show that it does not open, with what it is. */
class Shut extends Error {}

/** Stops one of those verbs before it reads such a file, once the words of the command are found right. */
export function mustOpen(verb: string, file: string): void {
  const shut = READS.has(verb) ? shutFile(file) : null;
  if (shut !== null) throw new Shut(shut);
}

/** `work` on a file that opens; for one that does not, what it is and how it opens, and no folder made for it. */
export async function opening(verb: string, file: string, work: () => Promise<Said>): Promise<Said> {
  const { folder } = pathsOf(file);
  const stood = existsSync(folder);
  try {
    return await work();
  } catch (error) {
    if (!READS.has(verb) || !(error instanceof Shut || error instanceof Unopened)) throw error;
    if (!stood) rmSync(folder, { recursive: true, force: true });
    return { exit: 2, text: `ao: ${basename(file)} ${error instanceof Shut ? error.message : shutBy(file, error.refusal)}.` };
  }
}
