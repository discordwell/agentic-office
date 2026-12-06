// Structured references (ECMA-376 Part 1, Microsoft's "Using structured references with Excel tables"): a table's
// name, then items for its parts (#All, #Data, #Headers, #Totals, #This Row or @) and its columns, one or a range.
// With no part the reference is the data rows; with no column, every column. `'` escapes [ ] # and '.
import type { Area } from "../reader/model.ts";
import type { Context, TableDef } from "./context.ts";
import type { Token } from "./tokens.ts";

type Part = "all" | "data" | "headers" | "totals" | "this";
const PARTS: ReadonlyMap<string, Part> = new Map([
  ["#all", "all"],
  ["#data", "data"],
  ["#headers", "headers"],
  ["#totals", "totals"],
  ["#this row", "this"],
]);

interface Spec {
  readonly parts: Part[];
  /** Column names, or a [first, last] range. */
  readonly columns: (string | readonly [string, string])[];
}

const unescape = (s: string): string => s.replace(/'(.)/g, "$1");

/** Splits "[a],[b]:[c]" at depth 0 into its bracketed items, ranges kept together. */
function items(s: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === "'") i++;
    else if (ch === "[") depth++;
    else if (ch === "]") depth--;
    else if (ch === "," && depth === 0) {
      out.push(s.slice(start, i).trim());
      start = i + 1;
    }
  }
  out.push(s.slice(start).trim());
  return out.filter((x) => x !== "");
}

function item(raw: string, spec: Spec): void {
  const range = /^\[((?:'.|[^\]])*)\]\s*:\s*\[((?:'.|[^\]])*)\]$/.exec(raw);
  if (range !== null) {
    spec.columns.push([unescape(range[1] ?? ""), unescape(range[2] ?? "")]);
    return;
  }
  const inner = raw.startsWith("[") && raw.endsWith("]") ? raw.slice(1, -1) : raw;
  const part = PARTS.get(inner.trim().toLowerCase());
  if (part !== undefined) spec.parts.push(part);
  else spec.columns.push(unescape(inner));
}

function parseSpec(bracketed: string): Spec {
  const inner = bracketed.slice(1, -1);
  const spec: Spec = { parts: [], columns: [] };
  if (inner.trim() === "") return spec;
  if (inner.startsWith("@")) {
    spec.parts.push("this");
    const rest = inner.slice(1).trim();
    if (rest.startsWith("[")) for (const i of items(rest)) item(i, spec);
    else if (rest !== "") spec.columns.push(unescape(rest));
    return spec;
  }
  if (!inner.startsWith("[")) {
    item(inner, spec);
    return spec;
  }
  for (const i of items(inner)) item(i, spec);
  return spec;
}

function rowsOf(
  def: TableDef,
  parts: readonly Part[],
  thisRow: number | null,
): [number, number] | null {
  const { top, bottom } = def.area;
  const dataTop = top + def.headerRows;
  const dataBottom = bottom - def.totalsRows;
  const segments = (parts.length === 0 ? ["data" as const] : parts).map(
    (p): [number, number] | null => {
      switch (p) {
        case "all":
          return [top, bottom];
        case "data":
          return dataTop <= dataBottom ? [dataTop, dataBottom] : null;
        case "headers":
          return def.headerRows > 0 ? [top, dataTop - 1] : null;
        case "totals":
          return def.totalsRows > 0 ? [dataBottom + 1, bottom] : null;
        case "this":
          return thisRow === null ? null : [thisRow, thisRow];
      }
    },
  );
  if (segments.some((s) => s === null)) return null;
  const s = segments as [number, number][];
  return [Math.min(...s.map((x) => x[0])), Math.max(...s.map((x) => x[1]))];
}

function colsOf(def: TableDef, columns: Spec["columns"]): [number, number] | null {
  if (columns.length === 0) return [def.area.left, def.area.right];
  const index = (name: string): number =>
    def.columns.findIndex((c) => c.toLowerCase() === name.toLowerCase());
  const idx = columns.flatMap((c) =>
    typeof c === "string" ? [index(c)] : [index(c[0]), index(c[1])],
  );
  if (idx.some((i) => i < 0)) return null;
  return [def.area.left + Math.min(...idx), def.area.left + Math.max(...idx)];
}

/** The cells a structured reference names, or null when the context has no such table, part or column. */
export function tableArea(
  t: Extract<Token, { kind: "table" }>,
  ctx: Context,
): ({ readonly sheet: string } & Area) | null {
  const tables = ctx.tables ?? [];
  const at = ctx.at;
  const def =
    t.table === null
      ? tables.find(
          (d) =>
            d.sheet === ctx.sheet &&
            at !== undefined &&
            at.row >= d.area.top &&
            at.row <= d.area.bottom &&
            at.col >= d.area.left &&
            at.col <= d.area.right,
        )
      : tables.find((d) => d.name.toLowerCase() === (t.table ?? "").toLowerCase());
  if (def === undefined) return null;
  const spec = parseSpec(t.spec);
  const rows = rowsOf(def, spec.parts, ctx.at?.row ?? null);
  const cols = colsOf(def, spec.columns);
  if (rows === null || cols === null) return null;
  return { sheet: def.sheet, top: rows[0], bottom: rows[1], left: cols[0], right: cols[1] };
}
