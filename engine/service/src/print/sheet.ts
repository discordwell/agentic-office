// A workbook drawn as PDF pages. LibreOffice draws its visible sheets in tab order, each with the print area, page
// breaks, direction, paper, headers, footers and repeated rows the file sets, from a copy ao writes first: only the
// sheets that print are visible, and each whose columns run past the page prints one page wide unless asked `as set`
// (the page set-up written by ao's own workbook writer). LibreOffice marks each sheet's first page with a bookmark
// titled with its name, which gives each sheet's pages. A formula's cell shows the value the file stores (sheet-values.ts);
// LibreOffice works out those with none stored, and each it shows as an error is named.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { printEstimate } from "../core/printing/index.ts";
import type { PrintAsk } from "../core/sheet-write/print.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../core/sml/index.ts";
import { converted, type Drew, type DrawRefused } from "./convert.ts";
import type { Lacking } from "./held.ts";
import { readPages } from "./pages-read.ts";
import { cellName } from "./sheet-cells.ts";
import { sheetCopy, type CopyAsk } from "./sheet-copy.ts";
import { faultsOf, type Fault } from "./sheet-faults.ts";
import { sheetSpans, type SheetSpan } from "./sheet-pages.ts";
import { storedCells } from "./sheet-values.ts";
import { sheetLacks, type SheetDrawn } from "./sheet-words.ts";
import type { DrawTools } from "./tools.ts";

export interface SheetPages {
  readonly name: string;
  /** Its pages in the drawing; null when the drawing marks no sheet's first page. */
  readonly pages: number | null;
  /** The percent it prints at, one page wide, where ao fitted its columns to the page; null at the file's own. */
  readonly fitted: number | null;
}

/** One sheet's formulas whose value the file does not store: their cells, "C3", and the functions they call. */
export interface Unstored {
  readonly sheet: string;
  readonly cells: readonly string[];
  readonly functions: readonly string[];
}

/** Cells of one sheet that show a mark in place of what the file holds: "#NAME?" in C2 and C5. */
export interface DrawnWrong {
  readonly sheet: string;
  readonly mark: string;
  readonly cells: readonly string[];
}

export interface WorkbookDrawn {
  readonly kind: "workbook";
  readonly asSet: boolean;
  /** The sheets were named, `sheets "A", "B"`. */
  readonly picked: boolean;
  /** Each sheet that gave pages, in tab order. */
  readonly sheets: readonly SheetPages[];
  /** The hidden sheets left out; none when the sheets were named. */
  readonly hidden: readonly string[];
  /** The sheets that print but gave no page, holding nothing to print. */
  readonly empty: readonly string[];
  readonly unstored: readonly Unstored[];
  /** The cells drawn as an error the file does not store. */
  readonly wrong: readonly DrawnWrong[];
  /** The cells with words the drawing lacks. */
  readonly lacks: readonly Lacking[];
}

const quoted = (names: readonly string[]): string => names.map((n) => JSON.stringify(n)).join(", ");

/** The places of the sheets that print, in tab order: the visible ones, or the ones named; or why a name is none. */
function printingOf(model: WorkbookModel, named: readonly string[] | null): number[] | string {
  const all = model.sheets.map((s, i) => ({ s, i }));
  if (named === null) return all.filter(({ s }) => s.state === "visible").map(({ i }) => i);
  const key = (n: string): string => n.toLocaleLowerCase("en");
  const missing = named.filter((n) => !model.sheets.some((s) => key(s.name) === key(n)));
  if (missing.length > 0)
    return `it has no sheet ${quoted(missing)}: its sheets are ${quoted(model.sheets.map((s) => s.name))}`;
  return all.filter(({ s }) => named.some((n) => key(n) === key(s.name))).map(({ i }) => i);
}

/** A sheet whose columns run past the page, set to print one page wide, and the percent that comes to. */
function fitOf(model: WorkbookModel, index: number): { ask: PrintAsk; scale: number } | null {
  const sheet = model.sheets[index];
  if (sheet?.kind !== "worksheet" || sheet.print.fitWidth) return null;
  if (printEstimate(model, sheet).across.length <= 1) return null;
  const to = { ...sheet.print, fitWidth: true };
  const fitted: SheetModel = { ...sheet, print: to };
  return { ask: { sheet, index, to }, scale: printEstimate(model, fitted).scale };
}

/** The formulas of the sheets that print whose value the file does not store. */
function unstoredOf(model: WorkbookModel, printing: readonly number[]): Unstored[] {
  return printing.flatMap((i) => {
    const sheet = model.sheets[i];
    if (sheet === undefined) return [];
    const cells: string[] = [];
    const functions = new Set<string>();
    for (const r of sheet.cells.rowNumbers())
      for (const c of sheet.cells.row(r)) {
        if (c.formula === null || c.cached !== null) continue;
        cells.push(cellName(c.at));
        for (const f of c.formula.functions) functions.add(f.replace(/^_xl(?:fn|ws)\./iu, ""));
      }
    return cells.length === 0 ? [] : [{ sheet: sheet.name, cells, functions: [...functions] }];
  });
}

/** One drawing of the workbook: its pages, which are each sheet's, and what it does not show as the file holds it. */
interface Round {
  readonly pdf: Uint8Array;
  readonly spans: readonly SheetSpan[] | null;
  /** Each sheet that prints with its pages as read; none when PDFium does not read the drawing. */
  readonly sheets: readonly SheetDrawn[];
  readonly faults: readonly Fault[];
}

interface Book {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

async function round(book: Book, ask: CopyAsk, tools: DrawTools): Promise<(Round & { readonly ok: true }) | DrawRefused> {
  const { model } = book;
  const copy = sheetCopy(book.doc, model, ask, book.bytes);
  if (typeof copy === "string") return { ok: false, why: "unreadable", detail: copy };
  const pdf = await converted(tools.converter, { name: book.name, bytes: copy }, "pdf", tools.left());
  if (!pdf.ok) return pdf;
  const spans = await sheetSpans(pdf.pdf, ask.printing.map((i) => model.sheets[i]?.name ?? ""));
  const read = await readPages(pdf.pdf, tools.engine);
  const sheets = ask.printing.flatMap((i, k) => {
    const sheet = model.sheets[i];
    const span = spans?.[k] ?? { first: 0, count: read?.length ?? 0 };
    return sheet === undefined || read === null
      ? []
      : [{ sheet, pages: read.slice(span.first, span.first + span.count) }];
  });
  return { ok: true, pdf: pdf.pdf, spans, sheets, faults: faultsOf(model, sheets, ask.stored) };
}

/** What the copy asks for once more where a drawing showed an error in a cell the file stores a value for. */
function mended(ask: CopyAsk, faults: readonly Fault[]): CopyAsk | null {
  const more = faults.map((f) => f.cell).filter((c) => c.cached !== null && c.formula !== null && !ask.stored.includes(c));
  return more.length === 0 ? null : { ...ask, stored: [...ask.stored, ...more] };
}

async function rounds(book: Book, ask: CopyAsk, tools: DrawTools): Promise<(Round & { readonly ok: true }) | DrawRefused> {
  const first = await round(book, ask, tools);
  const next = first.ok ? mended(ask, first.faults) : null;
  if (!first.ok || next === null) return first;
  const second = await round(book, next, tools);
  // The drawing before it stands: the receipt names what it does not show.
  return second.ok ? second : first;
}

/** The faults of a drawing by sheet and by what is shown in a cell's place. */
function drawnWrong(faults: readonly Fault[]): DrawnWrong[] {
  const groups = Map.groupBy(faults, (f) => `${f.mark} ${f.sheet.name}`);
  return [...groups.values()].flatMap((fs) => {
    const [one] = fs;
    return one === undefined
      ? []
      : [{ sheet: one.sheet.name, mark: one.mark, cells: fs.map((f) => cellName(f.cell.at)) }];
  });
}

export async function drawWorkbook(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "workbook" },
  tools: DrawTools,
): Promise<Drew<WorkbookDrawn>> {
  const opened = openPackage(source.bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (!opened.ok || read === null || !read.ok)
    return { ok: false, why: "unreadable", detail: "it does not open as a workbook" };
  const model = read.model;
  const printing = printingOf(model, settings.sheets);
  if (typeof printing === "string") return { ok: false, why: "asked", detail: printing };
  if (printing.length === 0) return { ok: false, why: "no_pages", detail: "every sheet is hidden" };
  const fits = new Map(
    (settings.asSet ? [] : printing).flatMap((i) => {
      const fit = fitOf(model, i);
      return fit === null ? [] : [[i, fit] as const];
    }),
  );
  const ask = { printing, fits: [...fits.values()].map((f) => f.ask), stored: storedCells(model) };
  const drawn = await rounds({ ...source, doc: opened.doc, model }, ask, tools);
  if (!drawn.ok) return drawn;
  const sheets = printing.map((i, k) => ({
    name: model.sheets[i]?.name ?? "",
    pages: drawn.spans?.[k]?.count ?? null,
    fitted: fits.get(i)?.scale ?? null,
  }));
  return {
    ok: true,
    pdf: drawn.pdf,
    facts: {
      kind: "workbook",
      asSet: settings.asSet,
      picked: settings.sheets !== null,
      sheets: sheets.filter((s) => s.pages !== 0),
      hidden: settings.sheets !== null ? [] : model.sheets.filter((s) => s.state !== "visible").map((s) => s.name),
      empty: sheets.filter((s) => s.pages === 0).map((s) => s.name),
      unstored: unstoredOf(model, printing),
      wrong: drawnWrong(drawn.faults),
      lacks: sheetLacks(model, drawn.sheets),
    },
  };
}
