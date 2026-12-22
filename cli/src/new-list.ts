// ao new <list.csv> --from "<book.xlsx> · sheet <name>": one sheet of a workbook as a list in a text file, .csv or
// .tsv, its values in full and plain and every one of them read back from the file against the sheet.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import { gridNotes, gridOf, gridSaid, listBytes, readSheetAsk, unlike, type SheetAsk } from "@agentic-office/service/ao/to-list";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core/opc";
import { readWorkbook, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { pathsOf } from "@agentic-office/host/state";
import { columnLetters } from "@agentic-office/types";
import { quotedArg, splitFrom } from "./from-arg.ts";
import { freePath, MADE, makeLine, oldFile } from "./old-forms.ts";
import type { Said } from "./verbs.ts";
import { readBase, unsavedOf } from "./xlsx/folder.ts";

const refused = (text: string): Said => ({ exit: 2, text: `ao: ${text}. Nothing was made.` });

/** The workbook, or why it is none. */
function bookOf(path: string): WorkbookModel | string {
  const name = basename(path);
  const old = oldFile(path);
  if (old?.to === ".xlsx") return `${name} is ${old.what}: make ${MADE[old.to]} from it first, ${makeLine(path, old)}, and the list from that`;
  if (!/\.xls[xm]$/iu.test(path)) return `a list is made of a workbook's sheet, and ${name} is no workbook (.xlsx)`;
  if (!existsSync(path)) return `no file ${path}`;
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) return opened.refusal.reason === "encrypted" ? `${name} opens with a password: give a copy of it saved without one` : `${name} cannot be read as a workbook: ${opened.refusal.detail}`;
  const read = readWorkbook(opened.doc);
  return read.ok ? read.model : `${name} cannot be read as a workbook: ${read.refusal.detail}`;
}

const sheetArg = (name: string): string => `sheet ${/[·"]/u.test(name) ? `"${name}"` : name}`;

/** The sheet asked for, or the only one that holds values; else why none is taken, with the line that names one. */
function sheetOf(model: WorkbookModel, ask: SheetAsk, book: string, line: (sheet: string) => string): SheetModel | string {
  const sheets = model.sheets.filter((s) => s.kind === "worksheet" && s.used !== null);
  const said = (all: readonly SheetModel[]): string => all.map((s) => `"${s.name}"${s.state === "visible" ? "" : " (hidden)"}`).join(", ");
  if (sheets.length === 0) return `no sheet of ${book} holds a value`;
  if (ask.sheet !== null) {
    const name = ask.sheet;
    const named = sheets.find((s) => s.name === name) ?? sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
    return named ?? `${book} has no sheet "${name}" with values; it has ${said(sheets)}`;
  }
  const seen = sheets.filter((s) => s.state === "visible");
  const [one, two] = seen.length === 0 ? sheets : seen;
  if (one !== undefined && two === undefined) return one;
  return `a list holds one sheet, and ${book} has ${sheets.length} with values: ${said(sheets)}. Name one: ${line(one?.name ?? "")}`;
}

export function newList(file: string, from: readonly string[], like: string | null): Said {
  if (like !== null) return refused("--from and --like do not go together: a list has no look");
  if (from.length > 1) return refused(`a list holds one sheet of one workbook: give one after --from, not ${from.length}`);
  if (existsSync(file)) return refused(`${file} is there already`);
  const { path, words } = splitFrom(from[0] ?? "");
  const book = basename(path);
  const ask = readSheetAsk(words);
  if ("why" in ask) return refused(`${book}: ${ask.why}`);
  const model = bookOf(path);
  if (typeof model === "string") return refused(model);
  const line = (name: string, settings: readonly string[]): string =>
    `ao new ${quotedArg(name)} --from ${quotedArg([path, ...settings].join(" · "))}`;
  const sheet = sheetOf(model, ask, book, (name) => line(file, [sheetArg(name)]));
  if (typeof sheet === "string") return refused(sheet);
  const grid = gridOf(model, sheet, ask);
  if (grid === null) return refused(`sheet "${sheet.name}" of ${book} holds no value in the cells asked for`);
  const separator = ask.separator ?? (ask.decimal === "comma" ? "semicolon" : /\.tsv$/iu.test(file) ? "tab" : "comma");
  const bytes = listBytes(grid, separator);
  const wrong = unlike(bytes, grid, separator, (row, col) => `${columnLetters(col)}${row}`) ?? ["the file does not read as a list"];
  writeFileSync(file, bytes, { flag: "wx" });
  const made = { model, sheet, grid, ask, separator, bytes };
  const said = words.split("·").map((w) => w.trim()).filter((w) => w !== "");
  const another = (setting: string): string => line(freePath(file), [...(ask.sheet === null && model.sheets.length > 1 ? [sheetArg(sheet.name)] : []), ...said, setting]);
  const back = `ao new ${quotedArg(freePath(`${file.slice(0, file.length - extname(file).length)}.xlsx`))} --from ${quotedArg(file)}`;
  const cells = grid.cells.flat().filter((c) => c !== null).length;
  const [paths, held] = [pathsOf(path), readBase(pathsOf(path))];
  const unsaved = held === null || !existsSync(paths.folder) ? [] : unsavedOf(paths, held);
  return {
    exit: wrong.length === 0 ? 0 : 1,
    text: [
      `Made ${basename(file)} from ${gridSaid(made, book)}.`,
      wrong.length === 0
        ? `All ${cells.toLocaleString("en-US")} values were read back from it and are the sheet's.`
        : `Of ${cells.toLocaleString("en-US")} values, ${wrong.length} are not the sheet's when read back: ${wrong.slice(0, 5).join(", ")}.`,
      ...(unsaved.length === 0 ? [] : [`- ${basename(paths.folder)} holds edits no save took, ${unsaved.slice(0, 3).join(", ")}: the list is of ${book} as it was last saved.`]),
      ...gridNotes(made, another, back).map((l) => `- ${l}`),
    ].join("\n"),
  };
}
