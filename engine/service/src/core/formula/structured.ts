// The brackets of a structured reference: Table1[Rate], Table1[[#This Row],[Rate]], Table1[[#Headers],[Q1]:[Q4]],
// [@Rate]. "'" escapes the next character of a column name.
import type { StructuredItem } from "./types.ts";

export interface StructuredReading {
  readonly item: StructuredItem;
  readonly column: string | null;
  readonly toColumn: string | null;
  /** A column name holds an escape, a risky feature. */
  readonly escaped: boolean;
}

const SPECIALS: Readonly<Record<string, StructuredItem>> = {
  "#all": "all",
  "#data": "data",
  "#headers": "headers",
  "#totals": "totals",
  "#this row": "this_row",
};

function unescape(name: string): string {
  return name.replace(/'(.)/gsu, "$1");
}

/** The top-level parts of a list such as "[#Headers],[Q1]:[Q4]", each with the separator before it. */
function parts(inner: string): { readonly text: string; readonly sep: "," | ":" | "" }[] | null {
  const out: { text: string; sep: "," | ":" | "" }[] = [];
  let sep: "," | ":" | "" = "";
  let i = 0;
  while (i < inner.length) {
    while (inner[i] === " ") i++;
    if (inner[i] !== "[") return null;
    let j = i + 1;
    while (j < inner.length && inner[j] !== "]") j += inner[j] === "'" ? 2 : 1;
    if (j >= inner.length) return null;
    out.push({ text: inner.slice(i + 1, j), sep });
    i = j + 1;
    while (inner[i] === " ") i++;
    const c = inner[i];
    if (c === undefined) break;
    if (c !== "," && c !== ":") return null;
    sep = c;
    i++;
  }
  return out;
}

function combine(items: readonly StructuredItem[]): StructuredItem | null {
  if (items.length === 0) return "data";
  if (items.length === 1) return items[0] ?? null;
  const set = new Set(items);
  if (set.size === 2 && set.has("headers") && set.has("data")) return "headers_data";
  if (set.size === 2 && set.has("data") && set.has("totals")) return "data_totals";
  return null;
}

function list(inner: string, thisRow: boolean): StructuredReading | null {
  const found = parts(inner);
  if (found === null) return null;
  const items: StructuredItem[] = thisRow ? ["this_row"] : [];
  const columns: string[] = [];
  let escaped = false;
  for (const p of found) {
    const special = SPECIALS[p.text.toLowerCase()];
    if (special !== undefined) items.push(special);
    else {
      if (p.sep === ":" ? columns.length !== 1 : columns.length > 0) return null;
      columns.push(unescape(p.text));
      escaped ||= p.text.includes("'");
    }
  }
  const item = combine(items);
  if (item === null || columns.length > 2) return null;
  return { item, column: columns[0] ?? null, toColumn: columns[1] ?? null, escaped };
}

/** What a structured reference's brackets select, or null when they are not one Excel writes. */
export function readStructured(body: string): StructuredReading | null {
  const inner = body.slice(1, -1);
  if (inner.startsWith("@")) {
    const rest = inner.slice(1);
    if (rest === "") return { item: "this_row", column: null, toColumn: null, escaped: false };
    if (rest.startsWith("[")) return list(rest, true);
    return {
      item: "this_row",
      column: unescape(rest),
      toColumn: null,
      escaped: rest.includes("'"),
    };
  }
  if (inner.startsWith("[") || inner === "") return list(inner, false);
  const special = SPECIALS[inner.toLowerCase()];
  if (special !== undefined) return { item: special, column: null, toColumn: null, escaped: false };
  return { item: "data", column: unescape(inner), toColumn: null, escaped: inner.includes("'") };
}

const ITEMS: Readonly<Record<StructuredItem, string>> = {
  all: "[#All]",
  data: "[#Data]",
  headers: "[#Headers]",
  totals: "[#Totals]",
  this_row: "[#This Row]",
  headers_data: "[#Headers],[#Data]",
  data_totals: "[#Data],[#Totals]",
};

/** A column name inside brackets: ', [, ] and # are escaped with '. */
export const escapedName = (name: string): string => name.replace(/['[\]#]/gu, "'$&");

/** The brackets as a file holds them: [@Rate], which only Excel's screen shows, is [[#This Row],[Rate]]. */
export function printStructured({ item, column, toColumn }: Omit<StructuredReading, "escaped">): string {
  if (column === null) return ITEMS[item].includes(",") ? `[${ITEMS[item]}]` : ITEMS[item];
  const one = `[${escapedName(column)}]`;
  const columns = toColumn === null ? one : `${one}:[${escapedName(toColumn)}]`;
  if (item === "data") return toColumn === null ? one : `[${columns}]`;
  return `[${ITEMS[item]},${columns}]`;
}
