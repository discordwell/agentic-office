// ao new <file.docx> --from <file.pdf>: a Word file made from a PDF's words. The PDF reader gives the text form
// (service ao/word-from-pdf); a new document's body.md takes its page set-up in one save, its words in a second, and
// its styles.md the PDF's look in a third, so the Word writer of any save writes the file. The PDF is not changed. The file is whole or not made: a
// save that does not write every line takes the file and its folder away, and says why. The PDF's words are then counted
// against the finished file's: one that is in neither the file nor the receipt is named, and the command ends as a fault does.
import { randomBytes } from "node:crypto";
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import {
  bodyText,
  finishedFile,
  lostSaid,
  lostWords,
  pageText,
  plainSaid,
  stylesText,
  withoutMarks,
  wordFromPdfBytes,
  type FromPdf,
  type Plain,
} from "@agentic-office/service/ao/word-from-pdf";
import { folderText } from "@agentic-office/host/page-marks";
import { keepNewFoot, keepNewPaper, keepTypedTables, pathsOf } from "@agentic-office/host/state";
import { bodyUnder } from "@agentic-office/host/store";
import { partFirst } from "./from-arg.ts";
import { aoNew } from "./new.ts";
import { above } from "./open-print.ts";
import { aoOpen, aoSave, type Asked, type Said } from "./verbs.ts";
import { wordOpened } from "./word-opened.ts";

type Read = Extract<FromPdf, { ok: true }>;

const refused = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });

/** Why `file` cannot be made from `from`, or null when it can. */
function cannotMake(file: string, from: readonly string[], like: string | null): string | null {
  if (!/\.docx$/iu.test(file))
    return `--from makes a Word file (.docx) from Word files, a PDF, .doc, .rtf or .odt, a workbook (.xlsx) from a PDF's tables, an .xls, .ods, .csv or .tsv, a deck (.pptx) from a .ppt or .odp, a list (.csv) from a workbook's sheet, or a PDF (.pdf) from PDFs, pictures, Word files, workbooks and decks: ${file} from ${from.join(", ")} is none of these`;
  if (like !== null) return "--from and --like do not go together: a Word file made from a PDF takes the PDF's look";
  if (from.length !== 1) return "--from takes one PDF for a Word file";
  if (/\.docx$/iu.test(from[0] ?? ""))
    return `--from joins two Word files or more, ao new "${file}" --from "${from[0]}" "<next>.docx"; a new one in the look of ${from[0]} is ao new "${file}" --like "${from[0]}"`;
  if (existsSync(file)) return `${file} is there already: ao open opens it`;
  const [source = ""] = from;
  if (!existsSync(source)) return partFirst(source) ?? `no file ${source}`;
  return /\.pdf$/iu.test(source) ? null : `--from makes a Word file from a PDF (.pdf), .doc, .rtf or .odt, and ${source} is none of these`;
}

/** The lines a save did not write, or null when it wrote them all. */
const notWritten = (s: Said): string | null =>
  s.exit !== 0 || /^Not written/mu.test(s.text) ? s.text : null;

/** One save of `name` in the folder, its text first put there. */
async function savedAs(file: string, name: string, text: string, asked: Asked, env: NodeJS.ProcessEnv) {
  writeFileSync(join(pathsOf(file).folder, name), text);
  return notWritten(await aoSave(file, asked, false, env));
}

/** The numbers the file's list items have in Word, as its folder shows them: one body.md, or a long file's parts in body/. */
function listNumbers(folder: string): string[] {
  return bodyUnder(folder).flatMap((f) => [...folderText(join(folder, f)).matchAll(/\u27e8([^\u27e9]*)\u27e9/gu)].map((m) => m[1] ?? ""));
}

/** A PDF's blocks written into the new file in its three saves; null when they wrote every line, else what the first to fail said. */
async function notMade(file: string, read: Read, asked: Asked, env: NodeJS.ProcessEnv): Promise<string | null> {
  const { folder } = pathsOf(file);
  const starter = folderText(join(folder, "body.md"));
  const first = /^\{[0-9a-z]{6}\}/u.exec(starter)?.[0] ?? "";
  const page = pageText(read.setup, first);
  const laid = page === starter ? null : await savedAs(file, "body.md", page, asked, env);
  const body = laid ?? (await savedAs(file, "body.md", bodyText(read.blocks, read.setup, first), asked, env));
  const looks = (): string => stylesText(readFileSync(join(folder, "styles.md"), "utf8"), read.looks);
  return body ?? savedAs(file, "styles.md", looks(), asked, env);
}

export async function newFromPdf(
  file: string,
  from: readonly string[],
  like: string | null,
  asked: Asked,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  const why = cannotMake(file, from, like);
  if (why !== null) return refused(why);
  const source = from[0] ?? "";
  const engine = pdfiumEngine();
  const read = await wordFromPdfBytes(
    new Uint8Array(readFileSync(source)),
    engine,
    { bytes: (n) => new Uint8Array(randomBytes(n)) },
    { file: basename(file), source: basename(source) },
  ).finally(() => engine.close());
  if (!read.ok) return refused(read.why);
  const p = pathsOf(file);
  // A mark never costs the file: a line whose marks the save cannot write is written plain, and the receipt names it.
  const plain: Plain["lines"][number][] = [];
  for (let blocks = read.blocks; ; ) {
    const made = await aoNew(file, null, asked);
    if (made.exit !== 0) return made;
    // Its paper is the PDF's, its pages are numbered and its tables look as the PDF's do.
    keepNewPaper(p, null);
    keepNewFoot(p, false);
    keepTypedTables(p, true);
    const refusal = await notMade(file, { ...read, blocks }, asked, env);
    if (refusal === null) break;
    rmSync(p.folder, { recursive: true, force: true });
    rmSync(p.file, { force: true });
    const next = withoutMarks(blocks, refusal);
    if (next === null)
      return {
        exit: 1,
        text: `ao: ${basename(file)} was not made: the Word writer did not take every line read from ${basename(source)}, so no file is left. Its words:\n${refusal}`,
      };
    blocks = next.blocks;
    plain.push(...next.lines);
  }
  keepTypedTables(p, false);
  // What no line of the folder says, as a list's levels, is put into the file itself, and the folder laid out from it.
  const finished = finishedFile(new Uint8Array(readFileSync(p.file)), read.finish);
  if (finished !== null) {
    rmSync(p.folder, { recursive: true, force: true });
    writeFileSync(p.file, finished);
    const opened = await aoOpen(file, asked);
    if (opened.exit !== 0) return opened;
  }
  // The proof that nothing is lost without a word: the PDF's words against the finished file's and the receipt's.
  const lost = lostSaid(lostWords(read.count, new Uint8Array(readFileSync(p.file)), listNumbers(p.folder)));
  const [head = "", ...rest] = read.said;
  return above([head, ...lost, ...plainSaid(plain), ...rest, ""], wordOpened(p), lost.length === 0 ? 0 : 1);
}
