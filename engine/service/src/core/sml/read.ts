// readWorkbook: the model of an opened spreadsheet package. It reads the workbook part, every sheet, the styles,
// strings, tables, names and notes, scans every kept part, settles each cell's role and the style classes, and lists
// the hidden facts. A part the model needs that is not well formed refuses the read.
import type { HiddenFact, OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { Area, PartName, SheetKey, XfIndex } from "@agentic-office/types";
import {
  LazyXml,
  mainDocumentPart,
  packageConformance,
  packageKind,
  packagePart,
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
import { comesNext } from "./earlier.ts";
import { hiddenFacts } from "./hidden.ts";
import { Forms } from "../formula/index.ts";
import { lastSegment } from "./kept-kinds.ts";
import { keptParts, reachAll } from "./kept.ts";
import type { RefWorld } from "./kept-refs.ts";
import type { ChartModel } from "./chart-model.ts";
import type {
  Note,
  PrintFacts,
  SheetKind,
  SheetModel,
  StyleTable,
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
import { rowProps } from "./row-props.ts";
import { sheetText } from "./sheet-rows.ts";
import { buildCells, NO_ROWS, xfsIn, type SheetRows } from "./store.ts";
import type { StylesRead } from "./styles.ts";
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

/** What the sheet's part holds round its rows, and those it leads to: the same object for as long as they are the same. */
interface SheetBody {
  readonly part: PartName | null;
  readonly kind: SheetKind;
  readonly draft: SheetDraft;
  readonly tables: readonly TableModel[];
  readonly notes: readonly Note[];
  readonly charts: readonly ChartModel[];
  readonly page: Omit<PrintFacts, "titleRows" | "titleCols">;
}
interface SheetRead {
  readonly entry: SheetEntry;
  readonly body: SheetBody;
  readonly rows: SheetRows;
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

function* readOne(
  doc: OpenDocument,
  main: PartName,
  entry: SheetEntry,
  book: BookParts,
  date1904: boolean,
  meter: WorkMeter,
): Steps<SheetRead | PackageRefusal> {
  const at = sheetPartOf(doc, main, entry);
  if (at === null)
    return {
      entry,
      body: { part: null, kind: "macrosheet", draft: EMPTY_DRAFT, tables: [], notes: [], charts: [], page: NO_PRINT },
      rows: NO_ROWS,
    };
  if (typeof at === "string") return { reason: "missing_part", detail: at };
  const xml = packagePart(doc, at.part)?.xml;
  if (!(xml instanceof LazyXml))
    return { reason: "missing_part", detail: `the sheet part ${at.part} is not in the package` };
  const read = yield* sheetText(xml, date1904, meter);
  if (!read.ok) return read.refusal;
  const { round, rows } = read.text;
  const beside = [entry.key, at.kind, book.dxfs, book.persons, book.themed];
  const make = (): ReturnType<typeof readOnce<SheetBody>> => {
    const r = bodyOf(doc, at, round, entry.key, book, meter);
    return "reason" in r ? { ok: false, refusal: r } : { ok: true, value: r };
  };
  const body = readOnce(doc, at.part, NONE_PAST, beside, make, round);
  return body.ok ? { entry, body: body.value, rows } : body.refusal;
}

/** A sheet links to charts, tables and notes, and what it is read from is all of them. */
const NONE_PAST: ReadonlySet<string> = new Set();

function bodyOf(
  doc: OpenDocument,
  at: { readonly part: PartName; readonly kind: SheetKind },
  round: XmlTokens,
  key: SheetKey,
  book: BookParts,
  meter: WorkMeter,
): SheetBody | PackageRefusal {
  const rels = relationshipsOf(doc, at.part);
  const rel = (id: string) => rels.find((r) => r.id === id);
  const draft = readSheet(round, { key, dxfs: book.dxfs, rel });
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
    charts: at.kind === "worksheet" ? readCharts(doc, at.part, book.themed) : [],
    page: pageOf(round),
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
  for (const { body } of sheets) {
    if (body.part === null) continue;
    const rels = relationshipsOf(doc, body.part);
    for (const [id, area] of body.draft.anchors) {
      const part = rels.find((r) => r.id === id)?.part;
      if (part != null) out.set(partKey(part), area);
    }
  }
  return out;
}

/** The style table with the classes the sheets use: the same object while they use the same as often. */
function stylesUsed(styles: StylesRead, sheets: readonly SheetRead[]): StyleTable {
  const used = new Map<XfIndex, number>();
  for (const { rows } of sheets)
    for (const c of rows.columns) for (const [xf, n] of xfsIn(c)) used.set(xf, (used.get(xf) ?? 0) + n);
  return once(styles, "table", [[...used].join(" ")], () => styleTable(styles, used));
}

/** The blocks of extLst where they stand in the whole part, which the text round the rows has nearer the front. */
function extIn({ ext }: SheetDraft, { head, pieces }: SheetRows): SheetDraft["ext"] {
  const by = ext.length === 0 ? 0 : pieces.reduce((n, p) => n + p.length, 0);
  return by === 0 ? ext : ext.map((e) => (e.src.start < head.length ? e : { ...e, src: { start: e.src.start + by, end: e.src.end + by } }));
}

/** The workbook with other sheets in their place; what it works out only for who asks stays so. */
export const withSheets = (m: WorkbookModel, sheets: readonly SheetModel[]): WorkbookModel =>
  Object.defineProperties({}, { ...Object.getOwnPropertyDescriptors(m), sheets: { value: sheets, enumerable: true } }) as WorkbookModel;

const READ = new WeakMap<OpenDocument, WorkbookRead>();

/** A caller that counts the work (`meter`) has a document read anew, and so has one that numbers its sheets by their names (`keys`). */
export const readWorkbook = (doc: OpenDocument, meter?: WorkMeter, keys: SheetKeys | null = null): WorkbookRead => atOnce(workbookSteps(doc, meter, keys));

/** As readWorkbook, in steps. A document never changes, so it is read once. */
export function* workbookSteps(doc: OpenDocument, meter?: WorkMeter, keys: SheetKeys | null = null): Steps<WorkbookRead> {
  if (meter !== undefined || keys !== null) return yield* readAnew(doc, meter ?? workMeter(), keys);
  const read = READ.get(doc) ?? (yield* readAnew(doc, workMeter(), null));
  READ.set(doc, read);
  return read;
}

function* readAnew(doc: OpenDocument, meter: WorkMeter, keys: SheetKeys | null): Steps<WorkbookRead> {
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
    const s = yield* readOne(doc, main, entry, parts.value, book.date1904, meter);
    if ("reason" in s) return { ok: false, refusal: s };
    sheets.push(s);
    yield;
  }
  const names = sheetNames(book.sheets);
  const named = JSON.stringify(book.sheets.map((s) => [s.name, s.key]));
  const forms = once(wb.value, "forms", [named], () => new Forms(names));
  const defined = definedNames(book.names, book.sheets, names);
  const tables = sheets.flatMap((s) => s.body.tables);
  const world: RefWorld = { names, order: book.sheets.map((s) => s.key), defined, tables };
  const placed = sheets.flatMap((s) =>
    s.body.part === null ? [] : [{ part: s.body.part, key: s.entry.key }],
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
  const modelOf = ({ entry, body, rows }: SheetRead): SheetModel => {
    const pivots = kept
      .filter((k) => k.kind === "pivot_table")
      .flatMap((k) => k.occupies.filter((o) => o.sheet === entry.key).map((o) => o.range));
    const d = body.draft;
    const { strings, dynamic } = parts.value;
    const built = once(rows, "cells", [entry.key, strings, dynamic, named, JSON.stringify(pivots)], () =>
      buildCells(rows, { sheet: entry.key, strings, names, named, forms, dynamic }, pivots),
    );
    const titles = {
      titleRows: titleRowsOf(defined, entry.key),
      titleCols: titleColsOf(defined, entry.key),
      area: areaOf(defined, entry.key),
    };
    const make = (): SheetModel => ({
      key: entry.key,
      name: entry.name,
      part: body.part,
      kind: body.kind,
      state: entry.state,
      protected: d.protected,
      openRanges: d.openRanges,
      used: built.used,
      frozen: d.frozen,
      defaultWidth: d.defaultWidth,
      defaultHeight: d.defaultHeight,
      cells: built.store,
      rows: rowProps(rows.columns),
      heightsByHand: new Set(rows.columns.flatMap((c) => c.byHand)),
      breaks: d.breaks,
      cols: d.cols,
      fitted: d.fitted,
      merges: d.merges,
      tables: body.tables,
      validations: d.validations,
      conditional: d.conditional,
      hyperlinks: d.hyperlinks,
      autoFilter: d.autoFilter,
      notes: body.notes,
      ext: extIn(d, rows),
      charts: body.charts,
      print: {
        ...body.page,
        titleRows: titles.titleRows,
        titleCols: titles.titleCols,
        page: { ...body.page.page, area: titles.area },
      },
      paper: paperOf(body.page.page),
    });
    return once(body, "model", [built.store, entry.key, entry.name, entry.state, JSON.stringify(titles)], () => {
      const now = make();
      comesNext(body, now);
      return now;
    });
  };
  const models: SheetModel[] = [];
  for (const s of sheets) {
    models.push(modelOf(s));
    yield;
  }
  const styles = stylesUsed(parts.value.styles, sheets);
  let hidden: HiddenFact[] | null = null;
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
      // Every cell is looked at for these: worked out for who asks.
      get hidden() {
        return (hidden ??= hiddenFacts({ sheets: models, styles, strings: parts.value.strings.unique, names: defined, kept, linkTarget: (k) => relationshipsOf(doc, k.part).find((r) => r.external)?.target ?? null }));
      },
      links: linkedBooks(doc, main, wb.value),
      opens: book.opens,
      part: main,
    },
  };
}
