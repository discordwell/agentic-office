// A formula through a sheet rename, a sheet delete or a table's reworded headings (headings.ts): a rename prints every
// reference that names the sheet with the new name, quoted as it needs; a delete leaves the text and names each
// reference that reads the sheet, a structured reference to a table on it among them, as a broken reference. A 3D
// reference whose span holds the deleted sheet refuses the op, since Excel would move its end or drop the sheet from
// it (inferred).
import { quoteSheet, type SheetKey } from "@agentic-office/types";
import { printWith,
  renameTokens,
  tokenizeFormula,
  type FormulaSite,
  type Prefix,
} from "../../formula/index.ts";
import type { WorkbookModel } from "../../sml/index.ts";
import type { FormulaShift } from "../formulas.ts";
import type { AnyChange, SheetRemoval, SheetRename, TabChange } from "../types.ts";
import { withHeadings } from "./headings.ts";

const same = (a: string | null, b: string): boolean =>
  a !== null && a.toLowerCase() === b.toLowerCase();

/** The sheet each table lives on, by name without case, for structured references. */
export function tableSheets(model: WorkbookModel): (name: string) => SheetKey | null {
  const by = new Map<string, SheetKey>();
  for (const s of model.sheets) for (const t of s.tables) by.set(t.name.toLowerCase(), s.key);
  return (name) => by.get(name.toLowerCase()) ?? null;
}

type Reading = "reads" | "spans" | "no";

/** Whether a prefix reads the deleted sheet: names it, or spans it as a 3D reference. */
function readsSheet(p: Prefix, site: FormulaSite, c: SheetRemoval): Reading {
  if (p.book !== null || p.first === null) return "no";
  if (p.last === null) return same(p.first, c.name) ? "reads" : "no";
  const at = [site.sheets.key(p.first), site.sheets.key(p.last)].map((k) =>
    k === null ? null : site.sheets.position(k),
  );
  const [x, y] = at;
  if (x === null || y === null || x === undefined || y === undefined) return "no";
  const [first, last] = [Math.min(x, y), Math.max(x, y)];
  // One between the two that name the span goes out of it, and the formula stays as it is written.
  if (c.breaks === true && c.position > first && c.position < last) return "no";
  return c.position >= first && c.position <= last ? "spans" : "no";
}

function ok(stored: string, text: string, broken: readonly string[]): FormulaShift {
  return { ok: true, text, changed: text !== stored, grown: false, plain: text, broken };
}

/** `stored`, a formula on `site.host` as the file holds it, after the tab change. */
export function tabFormula(
  stored: string,
  site: FormulaSite,
  c: TabChange,
  tables: (name: string) => SheetKey | null,
): FormulaShift {
  const t = tokenizeFormula(stored);
  if (!t.ok) return { ok: false, why: "unparsed" };
  if (c.kind === "rename") return ok(stored, renameTokens(t.tokens, c.from, c.to).text, []);
  if (c.kind === "rename_columns") return ok(stored, withHeadings(t.tokens, c), []);
  const broken: string[] = [];
  const gone = new Set<number>();
  for (const [at, k] of t.tokens.list.entries()) {
    const before = broken.length;
    if (k.kind !== "ref") continue;
    const text = stored.slice(k.start, k.end);
    if (k.prefix !== null) {
      const r = readsSheet(k.prefix, site, c);
      if (r === "spans") return { ok: false, why: "three_d_reference" };
      if (r === "reads") broken.push(text);
    } else if (k.target.kind === "structured" && k.target.table !== "") {
      if (tables(k.target.table) === c.sheet) broken.push(text);
    } else if (k.target.kind === "name" && tables(k.target.name) === c.sheet) broken.push(text);
    if (broken.length > before) gone.add(at);
  }
  return ok(stored, c.breaks === true && gone.size > 0 ? printWith(t.tokens, (_, at) => (gone.has(at) ? "#REF!" : null)) : stored, broken);
}

/** Whether a formula on sheet `host` may read what the change moves without naming it: not where only headings change. */
export const readsUnnamed = (c: AnyChange, host: SheetKey | null): boolean =>
  host === c.sheet && !("kind" in c && c.kind === "rename_columns");

/** The text names the sheet, quoted or not: a fail-closed test for a formula the tokenizer cannot read. */
export function namesSheet(text: string, name: string): boolean {
  const [t, n] = [text.toLowerCase(), name.toLowerCase()];
  return t.includes(n) || t.includes(n.replaceAll("'", "''"));
}

/**
 * A link's place in the workbook, `Sales!A1` or `'Q1 plan'!A1`, with the renamed sheet's new name; as it is when it
 * names another sheet, another workbook or none; null when it names the sheet in a form that cannot be read. Some
 * writers leave the quotes off a name that needs them, or put a # before the place.
 */
export function renamedPlace(place: string, c: SheetRename): string | null {
  const hash = place.startsWith("#") ? "#" : "";
  const bare = place.slice(hash.length);
  const bang = bare.lastIndexOf("!");
  const head = bare.slice(0, Math.max(0, bang));
  const quoted = /^'((?:[^']|'')+)'$/u.exec(head)?.[1];
  if (same(quoted?.replaceAll("''", "'") ?? head, c.from)) return `${hash}${quoteSheet(c.to)}${bare.slice(bang)}`;
  if (head.startsWith("[")) return place;
  const t = tokenizeFormula(bare);
  if (t.ok) return `${hash}${renameTokens(t.tokens, c.from, c.to).text}`;
  return namesSheet(bare, c.from) ? null : place;
}

/** The name of the sheet a tab change is about, or of the table whose headings change, as a formula names it before. */
export const tabName = (c: TabChange): string =>
  c.kind === "rename" ? c.from : c.kind === "rename_columns" ? c.table : c.name;

/** The name of the sheet or the table a change is about, as a formula's text names it before the change. */
export function changedName(model: WorkbookModel, c: AnyChange): string {
  if ("kind" in c) return tabName(c);
  return model.sheets.find((s) => s.key === c.sheet)?.name ?? "";
}
