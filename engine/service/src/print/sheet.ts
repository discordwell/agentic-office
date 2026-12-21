// A workbook drawn as PDF pages. LibreOffice draws its visible sheets in tab order, each with the print area, page
// breaks, direction, paper, headers, footers and repeated rows the file sets, from a copy ao writes first: only the
// sheets that print are visible, and each whose columns run past the page prints one page wide unless asked `as set`
// (the page set-up written by ao's own workbook writer). LibreOffice marks each sheet's first page with a bookmark
// titled with its name, which gives each sheet's pages. LibreOffice draws the value a formula's cell stores and works
// out the ones the file stores none for, so a function it lacks would show as an error: those are named.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, replaceParts, savePackage } from "../core/opc/index.ts";
import { printEstimate } from "../core/printing/index.ts";
import { printingOnly } from "../core/sheet-write/index.ts";
import { printEdits, type PrintAsk } from "../core/sheet-write/print.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../core/sml/index.ts";
import { converted, type Drew } from "./convert.ts";
import type { Lacking } from "./held.ts";
import { readPages } from "./pages-read.ts";
import { cellName } from "./sheet-cells.ts";
import { sheetSpans } from "./sheet-pages.ts";
import { sheetLacks } from "./sheet-words.ts";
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

/** The copy LibreOffice draws: the file itself when nothing is to change. */
function copyOf(
  doc: OpenDocument,
  model: WorkbookModel,
  printing: readonly number[],
  fits: readonly PrintAsk[],
  bytes: Uint8Array,
): Uint8Array | string {
  const shown = printingOnly(doc, model, printing, null);
  const edits = [...printEdits(doc, model, fits, []), ...(shown === null ? [] : [shown])];
  if (edits.length === 0) return bytes;
  const edited = replaceParts(doc, edits);
  return edited.ok ? savePackage(edited.doc) : edited.refusal.detail;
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

export async function drawWorkbook(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "workbook" },
  tools: DrawTools,
): Promise<Drew<WorkbookDrawn>> {
  const opened = openPackage(source.bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const book = opened.ok ? readWorkbook(opened.doc) : null;
  if (!opened.ok || book === null || !book.ok)
    return { ok: false, why: "unreadable", detail: "it does not open as a workbook" };
  const model = book.model;
  const printing = printingOf(model, settings.sheets);
  if (typeof printing === "string") return { ok: false, why: "asked", detail: printing };
  if (printing.length === 0) return { ok: false, why: "no_pages", detail: "every sheet is hidden" };
  const fits = new Map(
    (settings.asSet ? [] : printing).flatMap((i) => {
      const fit = fitOf(model, i);
      return fit === null ? [] : [[i, fit] as const];
    }),
  );
  const asks = [...fits.values()].map((f) => f.ask);
  const copy = copyOf(opened.doc, model, printing, asks, source.bytes);
  if (typeof copy === "string") return { ok: false, why: "unreadable", detail: copy };
  const pdf = await converted(tools.converter, { name: source.name, bytes: copy }, "pdf", tools.left());
  if (!pdf.ok) return pdf;
  const names = printing.map((i) => model.sheets[i]?.name ?? "");
  const spans = await sheetSpans(pdf.pdf, names);
  const sheets = printing.map((i, k) => ({
    name: names[k] ?? "",
    pages: spans?.[k]?.count ?? null,
    fitted: fits.get(i)?.scale ?? null,
  }));
  const read = await readPages(pdf.pdf, tools.engine);
  const drawn = printing.flatMap((i, k) => {
    const sheet = model.sheets[i];
    const span = spans?.[k] ?? { first: 0, count: read?.length ?? 0 };
    return sheet === undefined || read === null
      ? []
      : [{ sheet, pages: read.slice(span.first, span.first + span.count) }];
  });
  return {
    ok: true,
    pdf: pdf.pdf,
    facts: {
      kind: "workbook",
      asSet: settings.asSet,
      picked: settings.sheets !== null,
      sheets: sheets.filter((s) => s.pages !== 0),
      hidden: settings.sheets !== null ? [] : model.sheets.filter((s) => s.state !== "visible").map((s) => s.name),
      empty: sheets.filter((s) => s.pages === 0).map((s) => s.name),
      unstored: unstoredOf(model, printing),
      lacks: sheetLacks(model, drawn),
    },
  };
}
