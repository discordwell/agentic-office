// The workbook's package check: read from the draft's parts, never from the receipts. Rows and cells ascend with no
// duplicate address; every string, xf and dxf index resolves; every shared follower has a master; no two merges
// overlap; the calculation chain names formula cells; table headers equal their column names; and every cm resolves in
// the cell metadata.
import type { OpenDocument, SheetStatement } from "@agentic-office/contracts";
import { columnNumber, formatA1, type PartName } from "@agentic-office/types";
import { graphOf } from "../calc/index.ts";
import { LazyXml, packagePart, partXml } from "../opc/index.ts";
import { elementOf, FORMULA, HOLDS, HOLDS_BITS, once, rowsApart, type Columns, type SheetModel, type WorkbookModel } from "../sml/index.ts";

const ROW = /<row\b[^>]*?\br="(\d+)"/gu;
const CELL = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/gu;
const attr = (attrs: string, name: string): string | null =>
  new RegExp(`\\b${name}="([^"]*)"`, "u").exec(attrs)?.[1] ?? null;

function textOf(doc: OpenDocument, part: PartName | string): string | null {
  const r = partXml(doc, part);
  return r === undefined || !r.ok ? null : r.xml.text;
}

/** A sheet's text without its rows, which hold no colour rule. */
function roundText(doc: OpenDocument, part: PartName): string {
  const xml = packagePart(doc, part)?.xml;
  return xml instanceof LazyXml ? xml.round.text : "";
}

interface Scan {
  readonly part: PartName;
  readonly model: WorkbookModel;
  readonly cms: number;
}
interface Place {
  readonly row: number;
  readonly col: number;
}

function rowOrder(text: string, part: PartName): SheetStatement[] {
  const out: SheetStatement[] = [];
  let lastRow = 0;
  for (const rowMatch of text.matchAll(ROW)) {
    const row = Number(rowMatch[1]);
    if (row <= lastRow) out.push({ kind: "package.cell_order", part, at: `row ${row}` });
    lastRow = row;
  }
  return out;
}

/** A cell's place from its r, when it has one. */
function placeOf(r: string): Place | null {
  const at = /^([A-Z]+)(\d+)$/u.exec(r);
  return at === null ? null : { row: Number(at[2]), col: columnNumber(at[1] ?? "") };
}
const before = (a: Place, b: Place): boolean =>
  a.row < b.row || (a.row === b.row && a.col <= b.col);

/** index_out_of_range for one cell's xf and shared string, and array_metadata for its cm. */
function cellIndexes(s: Scan, attrs: string, body: string, at: string): SheetStatement[] {
  const out: SheetStatement[] = [];
  const xf = Number(attr(attrs, "s") ?? "0");
  if (xf >= s.model.styles.xfs.length)
    out.push({ kind: "package.index_out_of_range", part: s.part, at, index: "xf", value: xf });
  const v = attr(attrs, "t") === "s" ? Number(/<v>(\d+)<\/v>/u.exec(body)?.[1] ?? "-1") : -1;
  if (v >= s.model.strings.unique)
    out.push({ kind: "package.index_out_of_range", part: s.part, at, index: "string", value: v });
  const cm = attr(attrs, "cm");
  if (cm !== null && (Number(cm) < 1 || Number(cm) > s.cms))
    out.push({ kind: "package.array_metadata", part: s.part, at, cm: Number(cm) });
  return out;
}

/** A shared formula's group, and whether this cell is its master. */
function sharedOf(body: string): { readonly si: string; readonly master: boolean } | null {
  const f = /<f\b([^>]*)/u.exec(body)?.[1];
  if (f === undefined || attr(f, "t") !== "shared") return null;
  return { si: attr(f, "si") ?? "", master: attr(f, "ref") !== null };
}

function dxfStatements(text: string, s: Scan): SheetStatement[] {
  return [...text.matchAll(/<cfRule\b[^>]*?\bdxfId="(\d+)"/gu)]
    .map((d) => Number(d[1]))
    .filter((dxf) => dxf >= s.model.styles.dxfs)
    .map((value): SheetStatement => ({
      kind: "package.index_out_of_range",
      part: s.part,
      at: "conditional format",
      index: "dxf",
      value,
    }));
}

/** The highest xf and shared string that cells of a piece name, their cell metadata, and the shared groups they are of. */
const namedIn = (c: Columns) =>
  once(c, "named", [], () => {
    let [xf, string] = [0, -1];
    for (let n = 0; n < c.count; n++) {
      xf = Math.max(xf, c.xfs[n] ?? 0);
      if (((c.kinds[n] ?? 0) & HOLDS_BITS) === HOLDS.shared) string = Math.max(string, c.values[n] ?? -1);
    }
    const shared = [...c.formulas.values()].filter((f) => f.t === "shared");
    const cms = [...c.metas.values()].flatMap((m) => m.cm ?? []);
    return { xf, string, cms, masters: shared.flatMap((f) => (f.ref === undefined ? [] : [f.si])), all: new Set(shared.map((f) => f.si)) };
  });

/** Whether the numbers the cells are made of show already that none of them is out of order or names what is not there. */
function isSound(sheet: SheetModel, model: WorkbookModel, cms: number): boolean {
  const pieces = sheet.cells.parts.flatMap((p) => (p.columns === undefined ? [] : [p.columns]));
  if (pieces.length !== sheet.cells.parts.length || pieces.some((c) => !c.isInOrder)) return false;
  const named = pieces.map(namedIn);
  const masters = new Set(named.flatMap((x) => x.masters));
  return named.every((x) => x.xf < model.styles.xfs.length && x.string < model.strings.unique && x.cms.every((cm) => cm >= 1 && cm <= cms) && [...x.all].every((si) => masters.has(si)));
}

/**
 * The text of the rows that `base`, the workbook as it was, does not hold as they are; null for the whole part, as where
 * the lists the cells index are shorter than they were, or a formula that others share went or came.
 */
function rowsAnew(doc: OpenDocument, model: WorkbookModel, sheet: SheetModel, base: WorkbookModel): string | null {
  const was = base.sheets.find((s) => s.key === sheet.key)?.cells;
  const shorter = model.styles.xfs.length < base.styles.xfs.length || model.strings.unique < base.strings.unique;
  if (was === undefined || shorter) return null;
  const same = (r: number): boolean => JSON.stringify(was.row(r)) === JSON.stringify(sheet.cells.row(r));
  const apart = rowsApart(was, sheet.cells);
  const anew = apart.now.filter((r) => !same(r));
  const gone = apart.was.filter((r) => sheet.cells.row(r).length === 0);
  const shares = (r: number): boolean => [...was.row(r), ...sheet.cells.row(r)].some((c) => c.formula?.shared != null || c.cm !== null);
  if (anew.length * 4 > sheet.cells.rowNumbers().length || [...anew, ...gone].some(shares)) return null;
  return anew.map((r) => sheet.cells.row(r).map((c) => elementOf(doc, sheet, c.at) ?? "").join("")).join("");
}

/** cell_order, index_out_of_range, array_metadata and shared_formula_orphan on one worksheet part. */
function cellStatements(
  doc: OpenDocument,
  model: WorkbookModel,
  sheet: SheetModel,
  cms: number,
  base: WorkbookModel | null,
): SheetStatement[] {
  if (sheet.part !== null && isSound(sheet, model, cms)) return dxfStatements(roundText(doc, sheet.part), { part: sheet.part, model, cms });
  const text = sheet.part === null ? null : textOf(doc, sheet.part);
  if (sheet.part === null || text === null) return [];
  const s: Scan = { part: sheet.part, model, cms };
  const out = rowOrder(text, s.part);
  const looked = (base === null ? null : rowsAnew(doc, model, sheet, base)) ?? text;
  const masters = new Set<string>();
  const followers: { at: string; si: string }[] = [];
  let last: Place = { row: 0, col: 0 };
  for (const m of looked.matchAll(CELL)) {
    const attrs = m[1] ?? "";
    const r = attr(attrs, "r") ?? "";
    const now = placeOf(r);
    if (now !== null && before(now, last))
      out.push({ kind: "package.cell_order", part: s.part, at: r });
    last = now ?? last;
    const body = m[3] ?? "";
    out.push(...cellIndexes(s, attrs, body, r));
    const shared = sharedOf(body);
    if (shared?.master === true) masters.add(shared.si);
    else if (shared !== null) followers.push({ at: r, si: shared.si });
  }
  for (const f of followers)
    if (!masters.has(f.si))
      out.push({ kind: "package.shared_formula_orphan", part: s.part, at: f.at, si: Number(f.si) });
  return [...out, ...dxfStatements(text, s)];
}

function mergeStatements(sheet: SheetModel): SheetStatement[] {
  // From the top down, so that a merge is held only against those that begin before it ends.
  const down = sheet.merges.map((m, i) => ({ m, i })).sort((x, y) => x.m.top - y.m.top);
  const pairs: (readonly [number, number])[] = [];
  down.forEach(({ m: a, i }, k) => {
    for (let n = k + 1; n < down.length; n++) {
      const next = down[n];
      if (next === undefined || next.m.top > a.bottom) break;
      if (a.left <= next.m.right && next.m.left <= a.right)
        pairs.push([Math.min(i, next.i), Math.max(i, next.i)]);
    }
  });
  const shown = (i: number): string => {
    const m = sheet.merges[i];
    return m === undefined ? "" : formatA1(m, null);
  };
  return pairs
    .sort((x, y) => x[0] - y[0] || x[1] - y[1])
    .map(([i, j]) => ({
      kind: "package.merge_overlap",
      part: sheet.part ?? ("" as PartName),
      ranges: [shown(i), shown(j)],
    }));
}

function tableStatements(sheet: SheetModel): SheetStatement[] {
  const out: SheetStatement[] = [];
  for (const t of sheet.tables) {
    if (!t.header) continue;
    t.columns.forEach((c, i) => {
      const cell = sheet.cells.get(t.range.top, t.range.left + i);
      const shown =
        cell?.input.kind === "text"
          ? cell.input.s
          : cell?.cached?.kind === "text"
            ? cell.cached.s
            : null;
      if (shown !== null && shown !== c.name)
        out.push({
          kind: "package.table_header_mismatch",
          table: t.name,
          column: c.name,
          header: shown,
        });
    });
  }
  return out;
}

/** The calculation chain's entries that name a cell holding no formula. */
function chainStatements(doc: OpenDocument, model: WorkbookModel): SheetStatement[] {
  const part = "/xl/calcChain.xml";
  if (packagePart(doc, part) === undefined) return [];
  const text = textOf(doc, part);
  const xml = packagePart(doc, part)?.xml;
  if (text === null || xml == null) return [];
  // The same chain over the same formulas says the same.
  return once(xml, "stale entries", [graphOf(model)], () => staleEntries(text, model));
}

function staleEntries(text: string, model: WorkbookModel): SheetStatement[] {
  const out: SheetStatement[] = [];
  let index = 0;
  for (const m of text.matchAll(/<c\b([^>]*?)\/?>/gu)) {
    const attrs = m[1] ?? "";
    const i = attr(attrs, "i");
    if (i !== null) index = Number(i);
    const r = attr(attrs, "r");
    const sheet = model.sheets.find((s) => s.key === index) ?? model.sheets[index - 1];
    const at = r === null ? null : /^([A-Z]+)(\d+)$/u.exec(r);
    if (sheet === undefined || at === null) continue;
    const [row, col] = [Number(at[2]), columnNumber(at[1] ?? "")];
    const held = sheet.cells.parts[sheet.cells.pieceOf(row)]?.columns;
    if (((held?.kinds[held.cellAt(row, col)] ?? 0) & FORMULA) !== 0) continue;
    const c = sheet.cells.get(row, col);
    // The cells an array formula lays its answer over are in the chain beside the one that holds it.
    const laid = c?.role === "array_member" || c?.role === "spill_member" || c?.role === "data_table_member";
    if (c === undefined || (c.formula === null && !laid))
      out.push({ kind: "package.calc_chain_stale", at: `${sheet.name}!${r ?? ""}` });
  }
  return out;
}

function metadataCount(doc: OpenDocument): number {
  const text = textOf(doc, "/xl/metadata.xml");
  if (text === null) return 0;
  const block = /<cellMetadata\b[^>]*>([\s\S]*?)<\/cellMetadata>/u.exec(text)?.[1] ?? "";
  return [...block.matchAll(/<bk\b/gu)].length;
}

/** `base`: the workbook a turn began with, whose rows that stand as they stood say nothing new. */
export function sheetPackageStatements(doc: OpenDocument, model: WorkbookModel, base: WorkbookModel | null = null): SheetStatement[] {
  const cms = metadataCount(doc);
  return [
    ...model.sheets.flatMap((s) => [
      ...cellStatements(doc, model, s, cms, base),
      ...mergeStatements(s),
      ...tableStatements(s),
    ]),
    ...chainStatements(doc, model),
  ];
}
