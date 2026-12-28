// A workbook's save in memory: each of its turns opens the workbook session over the bytes as the last one left them,
// on a door and a side store that end with the call.
import { firstStyles } from "@agentic-office/service/core/sheet-write";
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  NO_ATTACHMENTS,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  type DocPolicy,
} from "@agentic-office/contracts";
import { newId, type Clock, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS, savePackage, replaceParts } from "@agentic-office/service/core";
import { openSheetSession } from "@agentic-office/service/engine";
import { bookAsOf, type AsOf, type AsOfWhat, type AsOfWhich } from "@agentic-office/service/core/calc";
import { refreshCaches } from "@agentic-office/service/core/sheet-ops";
import { layoutOf, type OpenTurn, type WorkbookLayout } from "@agentic-office/service/folder/xlsx";
import { regexRunner } from "@agentic-office/tools/regex";
import { readWorkbook } from "@agentic-office/service/core/sml";
import type { CallId, CellAt, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "../door.ts";
import { ENTROPY } from "../file.ts";
import type { OpenFile } from "../open.ts";
import { calculator } from "./calculator.ts";
import { isLocked } from "./facts.ts";
import { linesBeside, linesOf, type Lines, type Named } from "./lines.ts";
import { bookIn, written, type Book } from "./open.ts";
import { nowIn, type Reader } from "./reader.ts";

const NAME = "file.xlsx";

/** The file as a turn leaves it. */
export interface InMemory {
  readonly file: OpenFile;
  readonly book: Book;
  readonly locked: boolean;
  readonly layout: WorkbookLayout;
  /** Every line, and those beside the cells' and the looks': each laid out as it is asked for, once while the file is held. */
  readonly lines: Lines;
  readonly beside: readonly Named[];
}

/** A file's workbook laid out, once for as long as the file is held. */
export const inMemory = (file: OpenFile, book: Book): InMemory => file.held("workbook layout", () => laidOut(file, book));

/** A workbook laid out. */
function laidOut(file: OpenFile, book: Book): InMemory {
  const layout = layoutOf(NAME, book);
  return {
    file,
    book,
    locked: isLocked(book),
    layout,
    get lines() {
      return file.held("workbook lines", () => linesOf(layout));
    },
    get beside() {
      return file.held("workbook lines beside", () => linesBeside(book.model));
    },
  };
}

/** A workbook as it is at another moment: with the cells that count by the day worked out for it. */
export const bookFor = async (book: Book, reader: Reader, limitMs: number): Promise<Book> =>
  (await bookAsOf(book, { region: reader.region, now: nowIn(book.model, reader) }, calculator(), limitMs)).book;

/** A file as it is at another moment: with the cells that count by the day worked out for it; `older`: as bookAsOf says. */
export async function asOf({ book, file }: { readonly book: Book; readonly file: OpenFile }, reader: Reader, limitMs: number): Promise<Pick<InMemory, "book" | "layout" | "lines"> & Pick<AsOf, "older">> {
  const { book: then, older } = await bookAsOf(book, { region: reader.region, now: nowIn(book.model, reader) }, calculator(), limitMs);
  const layout = then === book ? inMemory(file, book).layout : layoutOf(NAME, then);
  return {
    book: then,
    older,
    layout,
    get lines() {
      return then === book ? inMemory(file, book).lines : linesOf(layout);
    },
  };
}

/** A workbook made of an open file, as the file it is saved to: what it shares with that one is not read again. */
function saved(book: Book, from: OpenFile): ReturnType<typeof bookIn> {
  const bytes = savePackage(book.doc);
  written(bytes, book, from);
  return bookIn(bytes);
}

/** The file with its formulas worked out for the reader, and nothing else of it changed; `older`: as bookAsOf says; `then`: the file with what it remembers of others anew. */
export async function workedOut(from: InMemory, reader: Reader, what: AsOfWhat | readonly CellAt[], limitMs: number, then: Pick<Book, "doc" | "model"> = from.book, fresh?: AsOfWhich): Promise<{ readonly at: InMemory; readonly older: AsOf["older"] }> {
  const { book, older, changed } = await bookAsOf(then, { region: reader.region, now: nowIn(from.book.model, reader) }, calculator(), limitMs, what, from.book, fresh);
  if (changed.length === 0 && book.doc === from.book.doc) return { at: from, older };
  const drawn = refreshCaches(book, changed);
  const opened = saved(typeof drawn === "string" ? book : drawn.book, from.file);
  if (!opened.ok) throw new CheckFailed(opened.refused.said);
  return { at: inMemory(opened.file, opened.book), older };
}

/** A workbook that lacks the lists of its styles, as some programs write one, with those of a new workbook: looks need them. */
export function withStyles(from: InMemory): InMemory {
  const { doc, model } = from.book;
  const edits = firstStyles(doc, model.part);
  const made = edits.length === 0 ? null : replaceParts(doc, edits);
  const read = made?.ok === true ? readWorkbook(made.doc) : null;
  const opened = made?.ok === true && read?.ok === true ? saved({ doc: made.doc, model: read.model }, from.file) : null;
  return opened?.ok === true ? inMemory(opened.file, opened.book) : from;
}

/** The longest a timer runs: a call with no limit to its formulas has this one. */
const LONGEST_MS = 2 ** 31 - 1;

/** A save whose file would not pass ao's own check of it: nothing is given back. */
export class CheckFailed extends Error {}

export interface Writing {
  /** Whose name new comments carry. */
  readonly author: string;
  readonly now: Date;
  /** Whose Excel the formulas are worked out for. */
  readonly reader: Reader;
  readonly onlyAsked: boolean;
  /** The milliseconds the formulas have, and what is left of them. */
  readonly limitMs: number;
  readonly left: () => number;
}

export async function openTurn({ author, now, reader, onlyAsked, left }: Writing, from: InMemory): Promise<OpenTurn<InMemory>> {
  const clock: Clock = { now: () => now };
  const id = newId<"file">(clock, ENTROPY);
  const door = new MemoryDoor({ id, open: from.file }, NAME);
  const policy: DocPolicy = {
    modeOf: () => "direct",
    protectedParts: () => [],
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    // An edit by address says what the cell is to hold, not what it held.
    sheetArm: () => ({ ...CONTROL_SHEET_ARM, expect: "optional" }),
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
    closing: "built",
    calcDeadlineMs: () => Math.min(left(), LONGEST_MS),
    widenCutText: false,
    onlyAskedLayout: onlyAsked,
    worksOutMissing: true,
    filterTakesRows: true,
    writesSpills: true,
    excelOf: { country: reader.country, now: nowIn(from.book.model, reader) },
    wholeSave: true,
  };
  const actor: ToolActor = { principal: "local", kind: "person", author };
  const s = openSheetSession(
    {
      door,
      sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, now),
      entropy: ENTROPY,
      clock,
      policy,
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: calculator(),
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments: NO_ATTACHMENTS,
      pdfium: NO_PDFIUM,
      pdfjs: NO_PDFJS,
    },
    newId<"session">(clock, ENTROPY),
    "turn-1" as TurnId,
    actor,
  );
  let calls = 0;
  return {
    s,
    file: id,
    call: () => `change-${++calls}` as CallId,
    async close() {
      const { workbooks = [] } = await s.closeTurn("end_of_turn");
      if (workbooks.some((d) => d.applied === "failed_checks")) throw new CheckFailed();
      const { bytes } = door.now();
      if (bytes === from.file.bytes) return from;
      const opened = bookIn(bytes);
      if (!opened.ok) throw new CheckFailed(opened.refused.said);
      return inMemory(opened.file, opened.book);
    },
    end: () => Promise.resolve(),
  };
}
