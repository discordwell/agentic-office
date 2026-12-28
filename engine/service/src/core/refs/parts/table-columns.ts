// A table's columns through a column insert or delete inside it. An insert adds one <tableColumn> per new column, with
// an id one above the largest in use and the name sent as header for the first, else the first free one of Column1,
// Column2 and on, and moves tableColumns count; phase 5 writes each name into its header cell. A delete removes the
// deleted columns' <tableColumn>s and moves the count, and a structured reference to a deleted column, in a formula, a
// name, a rule or a table formula, is a broken reference.
import type { RefusalReason } from "@agentic-office/contracts";
import { quoteSheet, type CellAt, type SheetKey } from "@agentic-office/types";
import { tokenizeFormula } from "../../formula/index.ts";
import { readStructured, type StructuredReading } from "../../formula/structured.ts";
import type { SheetModel, TableModel, WorkbookModel } from "../../sml/index.ts";
import { escapeAttribute, type XmlSplice, type XmlTokens } from "../../xml/index.ts";
import { addressAt } from "../../sheet-ops/context.ts";
import { attrAt, attrSplice, childNamed, childrenNamed, removal } from "../sheet-xml.ts";
import { deletedSpan } from "../span.ts";
import type { BrokenRef, HolderChange } from "../types.ts";

const fold = (s: string): string => s.toLowerCase();

/** The names the new columns take: the header for the first when one is sent, else the first free ColumnN. */
export function newColumnNames(
  t: TableModel,
  count: number,
  header: string | undefined,
): string[] | RefusalReason {
  const taken = new Set(t.columns.map((c) => fold(c.name)));
  if (header !== undefined && taken.has(fold(header)))
    return {
      code: "duplicate_header",
      table: t.name,
      header,
      names: t.columns.map((c) => c.name),
    };
  const out: string[] = [];
  let k = 1;
  for (let i = 0; i < count; i++) {
    if (i === 0 && header !== undefined) {
      out.push(header);
      taken.add(fold(header));
      continue;
    }
    while (taken.has(fold(`Column${k}`))) k++;
    out.push(`Column${k}`);
    taken.add(fold(`Column${k}`));
  }
  return out;
}

/** The splices of <tableColumns> for a column change inside the table at columns left..right. */
export function columnSplices(
  t: XmlTokens,
  table: TableModel,
  c: HolderChange,
): XmlSplice[] | RefusalReason {
  const list = childNamed(t, t.root, "tableColumns");
  if (list === undefined) return [];
  const items = childrenNamed(t, list, "tableColumn");
  const { left, right } = table.range;
  const out: XmlSplice[] = [];
  let count = items.length;
  if (c.delta > 0) {
    if (c.at <= left || c.at > right) return [];
    const names = newColumnNames(table, c.delta, c.header);
    if (!Array.isArray(names)) return names;
    const before = items[c.at - left];
    const tag = before === undefined ? "tableColumn" : tagOf(t, before);
    const top = Math.max(0, ...table.columns.map((x) => x.id));
    const xml = names
      .map((n, i) => `<${tag} id="${top + i + 1}" name="${escapeAttribute(n, '"')}"/>`)
      .join("");
    const at = before === undefined ? (t.start[t.pair[list] ?? list] ?? 0) : (t.start[before] ?? 0);
    out.push({ from: at, to: at, text: xml });
    count += c.delta;
  } else {
    const [d0, d1] = deletedSpan(c);
    items.forEach((el, i) => {
      if (left + i < d0 || left + i > d1) return;
      out.push(removal(t, el));
      count--;
    });
  }
  if (attrAt(t, list, "count") !== null) out.push(attrSplice(t, list, "count", String(count)));
  return out;
}

const tagOf = (t: XmlTokens, el: number): string =>
  t.source.slice((t.start[el] ?? 0) + 1, t.nameEnd[el]);

/** The names of the table's columns a delete of `c` takes. */
export function deletedNames(table: TableModel, c: HolderChange): Set<string> {
  const [d0, d1] = deletedSpan(c);
  const out = new Set<string>();
  table.columns.forEach((col, i) => {
    const at = table.range.left + i;
    if (at >= d0 && at <= d1) out.add(fold(col.name));
  });
  return out;
}

/** A formula text where it sits: the table an implicit structured reference names is the one around it, and the
 * column it sits in, which a column delete may take with it. */
interface Site {
  readonly text: string;
  readonly at: string;
  readonly table: string | null;
  readonly label: string | null;
  readonly sheet: SheetKey | null;
  readonly col: number | null;
}

function tableAround(sheet: SheetModel, at: CellAt): string | null {
  const t = sheet.tables.find(
    (x) =>
      at.row >= x.range.top &&
      at.row <= x.range.bottom &&
      at.col >= x.range.left &&
      at.col <= x.range.right,
  );
  return t?.name ?? null;
}

/** Every formula text of the workbook with where it sits: cells, names, rules (x14 ones too) and table formulas. */
export function formulaSites(model: WorkbookModel): Site[] {
  const out: Site[] = [];
  const none = { table: null, label: null, sheet: null, col: null };
  for (const s of model.sheets) {
    for (const r of s.cells.rowNumbers())
      for (const cell of s.cells.row(r)) {
        const f = cell.formula;
        if (f === null || f.stored === "") continue;
        const at = addressAt(model, cell.at);
        const table = tableAround(s, cell.at);
        out.push({ ...none, text: f.stored, at, table, sheet: s.key, col: cell.at.col });
      }
    const where = quoteSheet(s.name);
    for (const cf of s.conditional)
      for (const rule of cf.rules)
        for (const text of rule.formulas)
          out.push({ ...none, text, at: `conditional format on ${where}` });
    for (const v of s.validations)
      for (const text of [v.formula1, v.formula2 ?? ""])
        if (text !== "") out.push({ ...none, text, at: `validation on ${where}` });
    for (const t of s.tables)
      t.columns.forEach((col, i) => {
        for (const text of [col.calculated ?? "", col.totalsFormula ?? ""])
          if (text !== "")
            out.push({
              ...none,
              text,
              at: `table ${t.name}, column ${col.name}`,
              table: t.name,
              sheet: s.key,
              col: t.range.left + i,
            });
      });
  }
  for (const n of model.names) out.push({ ...none, text: n.formula, at: `name ${n.name}` });
  return out;
}

/** Each structured reference to the table in the formulas `sites` that `lost` takes for one to something it loses. */
function readersOf(table: TableModel, sites: readonly Site[], lost: (r: StructuredReading) => boolean): BrokenRef[] {
  const out: BrokenRef[] = [];
  for (const site of sites) {
    const t = tokenizeFormula(site.text.replace(/^=/u, ""));
    if (!t.ok) continue;
    for (const k of t.tokens.list) {
      if (k.kind !== "ref" || k.target.kind !== "structured" || k.prefix !== null) continue;
      const owner = k.target.table === "" ? site.table : k.target.table;
      if (owner === null || fold(owner) !== fold(table.name)) continue;
      const r = readStructured(k.target.body);
      if (r === null || !lost(r)) continue;
      out.push({
        at: site.at,
        formula: `=${site.text}`,
        reads: `${k.target.table}${k.target.body}`,
        label: site.label,
      });
    }
  }
  return out;
}

/** Each structured reference to a column the delete takes from the table, as a broken reference. A formula in a
 * deleted column goes with it. */
export function structuredReaders(
  model: WorkbookModel,
  table: TableModel,
  c: HolderChange,
): BrokenRef[] {
  const deleted = deletedNames(table, c);
  const [d0, d1] = deletedSpan(c);
  const stay = formulaSites(model).filter((s) => s.sheet !== c.sheet || s.col === null || s.col < d0 || s.col > d1);
  return readersOf(table, stay, (r) => [r.column, r.toColumn].some((x) => x !== null && deleted.has(fold(x))));
}

/** Each structured reference to the table's totals row, which a delete takes from it. */
export const totalsReaders = (model: WorkbookModel, table: TableModel): BrokenRef[] =>
  readersOf(table, formulaSites(model), (r) => r.item === "totals");
