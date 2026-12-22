// A workbook drawn as PDF pages. LibreOffice draws its visible sheets in tab order, each with the print area, page
// breaks, direction, paper, headers, footers and repeated rows the file sets, from a copy ao writes first: only the
// sheets that print are visible, and each prints one page wide unless asked `as set` or it has a column break of its
// own (the page set-up written by ao's own workbook writer). LibreOffice marks each sheet's first page with a bookmark
// titled with its name, which gives each sheet's pages. A formula's cell shows the value the file stores (sheet-values.ts);
// LibreOffice works out those with none stored, and each it shows as an error is named.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, type PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { newPaper, printEstimate } from "../core/printing/index.ts";
import { childNamed, childrenNamed, tokensOf } from "../core/refs/sheet-xml.ts";
import type { PrintAsk } from "../core/sheet-write/print.ts";
import { fitsPages, readWorkbook, type SheetModel, type WorkbookModel } from "../core/sml/index.ts";
import { converted, type Drew, type DrawRefused } from "./convert.ts";
import { faceSwaps, type FaceSwap } from "./fonts.ts";
import type { Lacking } from "./held.ts";
import { readPages } from "./pages-read.ts";
import { cellName } from "./sheet-cells.ts";
import { sheetCopy, type CopyAsk } from "./sheet-copy.ts";
import { faultsOf, isHashes, type Fault } from "./sheet-faults.ts";
import { sheetSpans, type SheetSpan } from "./sheet-pages.ts";
import { drawnSize } from "./sheet-size.ts";
import { storedCells } from "./sheet-values.ts";
import { widened } from "./sheet-widths.ts";
import { sheetFaces, sheetLacks, type SheetDrawn } from "./sheet-words.ts";
import type { DrawTools } from "./tools.ts";

export interface SheetPages {
  readonly name: string;
  /** Its pages in the drawing; null when the drawing marks no sheet's first page. */
  readonly pages: number | null;
  /** The percent it prints at, one page wide, where ao shrank its columns to the page; null at the file's own. */
  readonly fitted: number | null;
  /** The size most of its words are drawn at, in points; null when the drawing's words were not read. */
  readonly pt: number | null;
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
  /** The cells drawn as an error the file does not store, or a number as ###. */
  readonly wrong: readonly DrawnWrong[];
  /** The columns drawn wider than the file sets them, so that their numbers show. */
  readonly wider: readonly { readonly sheet: string; readonly columns: readonly string[] }[];
  /** The cells with words the drawing lacks. */
  readonly lacks: readonly Lacking[];
  readonly faces: readonly FaceSwap[];
}

/** Shrunk to this percent or more, a sheet reads as at its own size. */
const WHOLE = 97;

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

/**
 * A sheet set to print one page wide, and the percent that is expected to come to. LibreOffice shrinks what it draws to
 * fit and never enlarges it, and its columns are as wide as the faces here make them, so a sheet that would just fit
 * its page is set so too. One fitted to pages, with a column break of its own, or with a scale it fits its page at prints
 * as the file sets it.
 */
function fitOf(doc: OpenDocument, model: WorkbookModel, index: number): { ask: PrintAsk; expected: number } | null {
  const sheet = model.sheets[index];
  if (sheet?.kind !== "worksheet" || sheet.part === null || fitsPages(sheet.print)) return null;
  const wide = printEstimate(model, sheet).across.length > 1;
  if (!wide && (sheet.paper.scale ?? 100) !== 100) return null;
  const t = tokensOf(doc, sheet.part);
  const breaks = childNamed(t, t.root, "colBreaks");
  if (breaks !== undefined && childrenNamed(t, breaks, "brk").length > 0) return null;
  const page = { ...sheet.print.page, paper: newPaper(model, sheet) };
  const to = { ...sheet.print, fitWidth: true, page };
  const onePage: SheetModel = { ...sheet, print: to };
  return { ask: { sheet, index, to }, expected: wide ? printEstimate(model, onePage).scale : 100 };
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

/** The copy a PDF is drawn from, its sheets named one by one. */
type PagesAsk = CopyAsk & { readonly printing: readonly number[] };

interface Book {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

async function round(book: Book, ask: PagesAsk, tools: DrawTools): Promise<(Round & { readonly ok: true }) | DrawRefused> {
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

/** What the copy asks for once more, by what a drawing did not show as the file holds it; null for nothing more. */
function mended(model: WorkbookModel, ask: PagesAsk, faults: readonly Fault[]): PagesAsk | null {
  const narrow = faults.filter((f) => isHashes(f.mark));
  const stored = faults
    .filter((f) => !narrow.includes(f))
    .map((f) => f.cell)
    .filter((c) => c.cached !== null && c.formula !== null && !ask.stored.includes(c));
  if (narrow.length + stored.length === 0) return null;
  return { ...ask, stored: [...ask.stored, ...stored], widths: widened(model, ask.widths, narrow) };
}

/** Whether every sheet still prints on as many pages: a wider column can push another off its page. */
const keepsPages = (a: Round, b: Round): boolean =>
  a.spans === null || b.spans === null || b.spans.every((s, i) => s.count <= (a.spans?.[i]?.count ?? 0));

type Drawn = Round & { readonly ok: true; readonly ask: PagesAsk };

/**
 * The workbook drawn, and drawn once more where the first drawing shows an error the file does not store, or a number
 * as ###. The columns made wider stay so only where each sheet keeps its pages. The drawing before stands where the
 * next one fails: the receipt names what it does not show.
 */
async function rounds(book: Book, ask: PagesAsk, tools: DrawTools): Promise<Drawn | DrawRefused> {
  const first = await round(book, ask, tools);
  if (!first.ok) return first;
  const next = mended(book.model, ask, first.faults);
  if (next === null) return { ...first, ask };
  const second = await round(book, next, tools);
  if (second.ok && keepsPages(first, second)) return { ...second, ask: next };
  if (!second.ok || next.stored.length === ask.stored.length) return { ...first, ask };
  const plain = { ...next, widths: ask.widths };
  const third = await round(book, plain, tools);
  return third.ok ? { ...third, ask: plain } : { ...first, ask };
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

/** The columns made wider whose numbers now show. */
function widerOf(model: WorkbookModel, drawn: Drawn): WorkbookDrawn["wider"] {
  const still = (sheet: SheetModel, col: number): boolean =>
    drawn.faults.some((f) => isHashes(f.mark) && f.sheet === sheet && f.cell.at.col === col);
  return model.sheets.flatMap((s) => {
    const cols = [...(drawn.ask.widths.get(s.key)?.keys() ?? [])].filter((c) => !still(s, c));
    return cols.length === 0 ? [] : [{ sheet: s.name, columns: cols.sort((a, b) => a - b).map(columnLetters) }];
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
  if (printing.length === 0) {
    const all = model.sheets.map((s) => JSON.stringify(s.name)).join(", ");
    return { ok: false, why: "asked", detail: `every sheet of it is hidden (\`· sheets ${all}\` after its name draws them)` };
  }
  const fits = new Map(
    (settings.asSet ? [] : printing).flatMap((i) => {
      const fit = fitOf(opened.doc, model, i);
      return fit === null ? [] : [[i, fit] as const];
    }),
  );
  const ask = {
    printing,
    fits: [...fits.values()].map((f) => f.ask),
    stored: storedCells(model),
    widths: new Map(),
  };
  const drawn = await rounds({ ...source, doc: opened.doc, model }, ask, tools);
  if (!drawn.ok) return drawn;
  const sheets = printing.map((i, k) => {
    const sheet = drawn.sheets.find((s) => s.sheet === model.sheets[i]);
    const size = sheet === undefined ? null : drawnSize(model, sheet);
    const percent = Math.round(size?.percent ?? fits.get(i)?.expected ?? 100);
    return {
      name: model.sheets[i]?.name ?? "",
      pages: drawn.spans?.[k]?.count ?? null,
      fitted: fits.has(i) && percent < WHOLE ? percent : null,
      pt: size?.pt ?? null,
    };
  });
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
      wider: widerOf(model, drawn),
      lacks: sheetLacks(model, drawn.sheets),
      faces: faceSwaps(sheetFaces(model, drawn.sheets), drawn.sheets.flatMap((s) => s.pages)),
    },
  };
}
