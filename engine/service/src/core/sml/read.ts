// readWorkbook: the model of an opened spreadsheet package. It reads the workbook part, every sheet, the styles,
// strings, tables, names and notes, scans every kept part, settles each cell's role and the style classes, and lists
// the hidden facts. A part the model needs that is not well formed refuses the read.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { Area, PartName, SheetKey, XfIndex } from "@agentic-office/types";
import {
  mainDocumentPart,
  packageConformance,
  packageKind,
  partKey,
  readOnce,
  relationshipsOf,
  transitionalType,
} from "../opc/index.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { readBookParts, relOfType, tokensOf, type BookParts } from "./book-parts.ts";
import { readCharts } from "./charts.ts";
import { styleTable } from "./classes.ts";
import { hiddenFacts } from "./hidden.ts";
import { lastSegment } from "./kept-kinds.ts";
import { keptParts, reachAll } from "./kept.ts";
import type { RefWorld } from "./kept-refs.ts";
import type {
  CellModel,
  Note,
  PaperFacts,
  PrintFacts,
  SheetKind,
  SheetModel,
  TableModel,
  WorkbookModel,
} from "./model.ts";
import { linkedBooks } from "./links.ts";
import { definedNames, sheetNames } from "./names.ts";
import { once } from "./once.ts";
import { mergeNotes, readComments, readThreaded } from "./notes.ts";
import { areaOf } from "./page-settings.ts";
import { NO_PRINT, pageOf, paperOf, titleColsOf, titleRowsOf } from "./print.ts";
import { EMPTY_DRAFT, readSheet, type SheetDraft } from "./sheet.ts";
import { buildCells } from "./store.ts";
import { readTable } from "./tables.ts";
import { readWorkbookPart, type SheetEntry, type SheetKeys } from "./workbook.ts";
import { attr } from "./xml.ts";

export type WorkbookRead =
  | { readonly ok: true; readonly model: WorkbookModel }
  | { readonly ok: false; readonly refusal: PackageRefusal };

const SHEET_KINDS: ReadonlyMap<string, SheetKind> = new Map([
  ["worksheet", "worksheet"],
  ["chartsheet", "chartsheet"],
  ["dialogsheet", "dialogsheet"],
  ["xlMacrosheet", "macrosheet"],
  ["xlIntlMacrosheet", "macrosheet"],
]);

const refuse = (reason: PackageRefusal["reason"], detail: string): WorkbookRead => ({
  ok: false,
  refusal: { reason, detail },
});

interface SheetRead {
  readonly entry: SheetEntry;
  readonly part: PartName | null;
  readonly kind: SheetKind;
  readonly draft: SheetDraft;
  readonly tables: readonly TableModel[];
  readonly notes: readonly Note[];
  readonly page: Omit<PrintFacts, "titleRows" | "titleCols">;
}

/** The sheet's part and kind; null for a sheet whose r:id names no relationship (model.ts, SheetModel.part). */
function sheetPartOf(
  doc: OpenDocument,
  main: PartName,
  entry: SheetEntry,
): { part: PartName; kind: SheetKind } | null | string {
  const rel = relationshipsOf(doc, main).find((r) => r.id === entry.rid);
  if (rel === undefined) return null;
  const kind = SHEET_KINDS.get(lastSegment(transitionalType(rel.type)));
  if (rel.part === null || kind === undefined)
    return `sheet "${entry.name}" names no sheet part (r:id ${entry.rid ?? "none"})`;
  return { part: rel.part, kind };
}

function readOne(
  doc: OpenDocument,
  main: PartName,
  entry: SheetEntry,
  book: BookParts,
  date1904: boolean,
  meter: WorkMeter,
): SheetRead | PackageRefusal {
  const at = sheetPartOf(doc, main, entry);
  if (at === null)
    return {
      entry,
      part: null,
      kind: "macrosheet",
      draft: EMPTY_DRAFT,
      tables: [],
      notes: [],
      page: NO_PRINT,
    };
  if (typeof at === "string") return { reason: "missing_part", detail: at };
  const beside = [entry.key, at.kind, book.strings, book.dxfs, book.persons, date1904];
  const body = readOnce(doc, at.part, NONE_PAST, beside, () => {
    const r = bodyOf(doc, at, entry.key, book, date1904, meter);
    return "reason" in r ? { ok: false, refusal: r } : { ok: true, value: r };
  });
  return body.ok ? { entry, ...body.value } : body.refusal;
}

/** A sheet links to charts, tables and notes, and what it is read from is all of them. */
const NONE_PAST: ReadonlySet<string> = new Set();

function bodyOf(
  doc: OpenDocument,
  at: { readonly part: PartName; readonly kind: SheetKind },
  key: SheetKey,
  book: BookParts,
  date1904: boolean,
  meter: WorkMeter,
): Omit<SheetRead, "entry"> | PackageRefusal {
  const t = tokensOf(doc, at.part, meter);
  if (!t.ok) return t.refusal;
  if (t.value === null)
    return { reason: "missing_part", detail: `the sheet part ${at.part} is not in the package` };
  const rels = relationshipsOf(doc, at.part);
  const rel = (id: string) => rels.find((r) => r.id === id);
  const draft = readSheet(t.value, {
    key,
    strings: book.strings,
    date1904,
    dxfs: book.dxfs,
    rel,
  });
  const tables: TableModel[] = [];
  for (const id of draft.tableIds) {
    const part = rel(id)?.part;
    const tt = tokensOf(doc, part, meter);
    if (!tt.ok) return tt.refusal;
    const table =
      tt.value === null || part == null
        ? null
        : readTable(tt.value, part, key, queryOf(doc, part, meter));
    if (typeof table === "string") return { reason: "xml_malformed", detail: table };
    if (table !== null) tables.push(table);
  }
  const notesOf = (segment: string, read: (x: XmlTokens, p: PartName) => Note[]): Note[] => {
    const r = relOfType(rels, segment);
    const x = r?.part == null ? null : tokensOf(doc, r.part, meter);
    return x?.ok === true && x.value !== null && r?.part != null ? read(x.value, r.part) : [];
  };
  const legacy = notesOf("comments", (x, p) => readComments(x, p, key));
  const threaded = notesOf("threadedComment", (x, p) =>
    readThreaded(x, p, key, book.persons),
  );
  return {
    part: at.part,
    kind: at.kind,
    draft,
    tables,
    notes: mergeNotes(legacy, threaded),
    page: pageOf(t.value),
  };
}

/** The name of the query table a table part's relationship reaches, or null. */
function queryOf(doc: OpenDocument, table: PartName, meter: WorkMeter): string | null {
  const t = tokensOf(doc, relOfType(relationshipsOf(doc, table), "queryTable")?.part, meter);
  return t.ok && t.value !== null ? (attr(t.value, t.value.root, "name") ?? null) : null;
}

/** OLE objects' and controls' anchors on their sheets, by the part key of the object. */
function anchorsByPart(doc: OpenDocument, sheets: readonly SheetRead[]): Map<string, Area> {
  const out = new Map<string, Area>();
  for (const s of sheets) {
    if (s.part === null) continue;
    const rels = relationshipsOf(doc, s.part);
    for (const [id, area] of s.draft.anchors) {
      const part = rels.find((r) => r.id === id)?.part;
      if (part != null) out.set(partKey(part), area);
    }
  }
  return out;
}

type Runs = readonly (readonly [xf: XfIndex, cells: number])[];
/** A row's cell formats in runs, which another draft that holds the row shares. */
const RUNS = new WeakMap<readonly CellModel[], Runs>();
function runsOf(row: readonly CellModel[]): Runs {
  const had = RUNS.get(row);
  if (had !== undefined) return had;
  const out: [XfIndex, number][] = [];
  for (const c of row) {
    const last = out.at(-1);
    if (last !== undefined && last[0] === c.xf) last[1]++;
    else out.push([c.xf, 1]);
  }
  RUNS.set(row, out);
  return out;
}

/** How many cells each cell format has, in the order the sheets' tabs come to them. */
function xfsInTabOrder(sheets: readonly SheetModel[]): ReadonlyMap<XfIndex, number> {
  const counts = new Map<XfIndex, number>();
  for (const s of sheets) for (const r of s.cells.rowNumbers()) for (const [xf, n] of runsOf(s.cells.row(r))) counts.set(xf, (counts.get(xf) ?? 0) + n);
  return counts;
}

const READ = new WeakMap<OpenDocument, WorkbookRead>();

/** `keys`: numbers for its sheets by their names, in place of the file's own. A document never changes, so it is read once. */
export const readWorkbook = (doc: OpenDocument, meter?: WorkMeter, keys: SheetKeys | null = null): WorkbookRead => atOnce(workbookSteps(doc, meter, keys));

/** As readWorkbook, in steps. */
export function* workbookSteps(doc: OpenDocument, meter?: WorkMeter, keys: SheetKeys | null = null): Steps<WorkbookRead> {
  const had = meter === undefined && keys === null ? READ.get(doc) : undefined;
  if (had !== undefined) return had;
  const read = yield* readNow(doc, meter ?? workMeter(), keys);
  if (meter === undefined && keys === null) READ.set(doc, read);
  return read;
}

function* readNow(doc: OpenDocument, meter: WorkMeter, keys: SheetKeys | null): Steps<WorkbookRead> {
  if (packageKind(doc) !== "spreadsheet")
    return refuse("unsupported_main_part", "the package is not a workbook");
  const main = mainDocumentPart(doc);
  const wb = tokensOf(doc, main, meter);
  if (!wb.ok) return { ok: false, refusal: wb.refusal };
  if (wb.value === null) return refuse("missing_part", `the workbook part ${main} has no XML`);
  const read = readWorkbookPart(wb.value, keys);
  if (!read.ok) return refuse(read.reason, `${main}: ${read.detail}`);
  const book = read.book;
  const parts = readBookParts(doc, main, meter);
  if (!parts.ok) return { ok: false, refusal: parts.refusal };
  yield;
  const sheets: SheetRead[] = [];
  for (const entry of book.sheets) {
    const s = readOne(doc, main, entry, parts.value, book.date1904, meter);
    if ("reason" in s) return { ok: false, refusal: s };
    sheets.push(s);
    yield;
  }
  const names = sheetNames(book.sheets);
  const named = JSON.stringify(book.sheets.map((s) => [s.name, s.key]));
  const defined = definedNames(book.names, book.sheets, names);
  const tables = sheets.flatMap((s) => s.tables);
  const world: RefWorld = { names, order: book.sheets.map((s) => s.key), defined, tables };
  const placed = sheets.flatMap((s) =>
    s.part === null ? [] : [{ part: s.part, key: s.entry.key }],
  );
  const sheetParts = new Map(placed.map((s) => [partKey(s.part), s.key] as const));
  const modeled = new Set(
    [main, ...placed.map((s) => s.part), ...tables.map((t) => t.part), ...parts.value.modeled].map(
      partKey,
    ),
  );
  const byKey = new Map(book.sheets.map((s) => [s.key, s.name] as const));
  const kept = keptParts({
    doc,
    world,
    modeled,
    reach: reachAll(doc, sheetParts),
    tablesByPart: new Map(tables.map((t) => [partKey(t.part), t] as const)),
    anchors: anchorsByPart(doc, sheets),
    sheetName: (key: SheetKey) => byKey.get(key) ?? String(key),
    meter,
  });
  yield;
  const modelOf = (s: SheetRead): SheetModel => {
    const pivots = kept
      .filter((k) => k.kind === "pivot_table")
      .flatMap((k) => k.occupies.filter((o) => o.sheet === s.entry.key).map((o) => o.range));
    const built = once(s.draft, "cells", [parts.value.dynamic, named, JSON.stringify(pivots)], () =>
      buildCells(s.entry.key, s.draft.raw, names, parts.value.dynamic, pivots, named),
    );
    const d = s.draft;
    return {
      key: s.entry.key,
      name: s.entry.name,
      part: s.part,
      kind: s.kind,
      state: s.entry.state,
      protected: d.protected,
      openRanges: d.openRanges,
      used: built.used,
      frozen: d.frozen,
      defaultWidth: d.defaultWidth,
      defaultHeight: d.defaultHeight,
      cells: built.store,
      rows: d.rows,
      heightsByHand: d.heightsByHand,
      breaks: d.breaks,
      cols: d.cols,
      fitted: d.fitted,
      merges: d.merges,
      tables: s.tables,
      validations: d.validations,
      conditional: d.conditional,
      hyperlinks: d.hyperlinks,
      autoFilter: d.autoFilter,
      notes: s.notes,
      ext: d.ext,
      charts: s.part === null || s.kind !== "worksheet" ? [] : readCharts(doc, s.part),
      print: {
        ...s.page,
        titleRows: titleRowsOf(defined, s.entry.key),
        titleCols: titleColsOf(defined, s.entry.key),
        page: { ...s.page.page, area: areaOf(defined, s.entry.key) },
      },
      paper: paperOf(s.page.page),
    };
  };
  const models: SheetModel[] = [];
  for (const s of sheets) {
    models.push(modelOf(s));
    yield;
  }
  const styles = styleTable(parts.value.styles, xfsInTabOrder(models));
  const hidden = hiddenFacts({
    sheets: models,
    styles,
    names: defined,
    kept,
    linkTarget: (k) => relationshipsOf(doc, k.part).find((r) => r.external)?.target ?? null,
  });
  return {
    ok: true,
    model: {
      sheets: models,
      names: defined,
      styles,
      strings: parts.value.strings,
      calc: book.calc,
      date1904: book.date1904,
      savedBy: parts.value.savedBy,
      strict: packageConformance(doc) === "strict" || book.strictRoot,
      kept,
      hidden,
      links: linkedBooks(doc, main, wb.value),
      opens: book.opens,
      part: main,
    },
  };
}
