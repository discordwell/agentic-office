// ao new for a Word file or a workbook (a deck's is deck/new.ts): a Word file made where none is, from doc.create's
// starter or in another file's look (core/starters/like.ts), or a workbook from doc.create's workbook starter, then
// laid out as ao open lays out any file, so it is edited and saved as any other. The lists the other file used and the
// look of its tables stay with the session, for the new file's own.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { titleOf } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, docxLike, docxStarter, openPackage, xlsxStarter } from "@agentic-office/service/core";
import {
  keepNewFoot,
  keepNewLanguage,
  keepNewPaper,
  keepOwnLists,
  keepOwnTable,
  pathsOf,
} from "@agentic-office/host/state";
import { isList } from "./old-forms.ts";
import { above } from "./open-print.ts";
import { shutFile } from "./shut-file.ts";
import { aoOpen, type Asked, type Said } from "./verbs.ts";
import { xlsxOpen } from "./xlsx/verbs.ts";

const isWord = (path: string): boolean => /\.docx$/iu.test(path);
const isBook = (path: string): boolean => /\.xlsx$/iu.test(path);

/** Why ao new cannot make `file` like `like`, or null when it can. */
function cannotMake(file: string, like: string | null): string | null {
  if (isList(file)) return `ao: a list is made of a workbook's sheet: ao new "${file}" --from "<book.xlsx> · sheet <name>"`;
  if (!isWord(file) && !isBook(file))
    return `ao: new makes a Word file, a workbook or a deck: give ${file} a name that ends in .docx, .xlsx or .pptx`;
  if (existsSync(file)) return `ao: ${file} is there already: ao open opens it`;
  if (like === null) return null;
  if (isBook(file))
    return "ao: --like takes a Word file's look; a new workbook starts with one empty sheet";
  if (!existsSync(like)) return `ao: no file ${like}`;
  if (isWord(like)) {
    const shut = shutFile(like);
    return shut === null ? null : `ao: ${basename(like)} ${shut}. Nothing was made.`;
  }
  // A PDF holds no Word page set-up to copy; its size, which its folder names, goes on the new file's last line.
  if (/\.pdf$/iu.test(like))
    return `ao: --like takes a Word file (.docx), and ${like} is a PDF. Make the file with ao new "${file}"; then the last line of its body.md takes the PDF's page size, which ao open "${like}" names, and margins, as [A4 portrait · margins 72 pt] ⟦end of the document⟧, and ao save sets them.`;
  return `ao: --like takes a Word file (.docx), and ${like} is not one`;
}

/** What is said of a model that begins with its title: a file made in its look has the style, and nothing shows that a line of it stood there. */
function titleSaid(like: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(like)), DEFAULT_LIMITS);
  const title = opened.ok ? titleOf(opened.doc) : null;
  return title === null ? [] : [`${basename(like)} begins with its title, "${title}", in the style Title: begin this file's body.md with its own, \`[Title] Words\`.`];
}

export async function aoNew(file: string, like: string | null, asked: Asked): Promise<Said> {
  const why = cannotMake(file, like);
  if (why !== null) return { exit: 2, text: why };
  if (isBook(file)) {
    writeFileSync(file, xlsxStarter(), { flag: "wx" });
    const opened = await xlsxOpen(file, asked, false);
    return above([`Made ${basename(file)}, a new workbook.`], opened);
  }
  const made =
    like === null
      ? { bytes: docxStarter("letter"), lists: [], table: null }
      : docxLike(new Uint8Array(readFileSync(like)));
  if (typeof made === "string")
    return { exit: 2, text: `ao: ${like ?? file} cannot be read as a Word file: ${made}` };
  writeFileSync(file, made.bytes, { flag: "wx" });
  const what =
    like === null
      ? "a new Word file on US Letter, which its first save makes A4 where the text's language is of a country that prints on A4"
      : `a new Word file in the styles, page set-up, header and footer of ${basename(like)}, with none of its text`;
  const opened = await aoOpen(file, asked);
  if (opened.exit === 0) {
    keepOwnLists(pathsOf(file), made.lists);
    keepOwnTable(pathsOf(file), made.table);
    keepNewPaper(pathsOf(file), like === null ? "new" : null);
    keepNewLanguage(pathsOf(file), like === null);
    keepNewFoot(pathsOf(file), like === null);
  }
  return above([`Made ${basename(file)}, ${what}.`, ...(like === null ? [] : titleSaid(like))], opened);
}
