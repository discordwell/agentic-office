// Which line of a call a refusal is about, and what goes again without it. One bad line costs only itself: where a
// refusal names a line, by its place, its cell or the sheet its formula reads, the rest goes again without it; where it
// names none, the call goes again in halves, down to the line it is about. Only a refusal of the whole sheet the call
// writes, a protected one, is every line's.
import type { RefusalReason } from "@agentic-office/contracts";
import { parseA1 } from "@agentic-office/types";
import { recounted, withoutValues } from "./apart.ts";
import { addressesOf, opNamed, readsSheet, type Call, type Item } from "@agentic-office/service/ao/xlsx";

const SHEET = /^(?:'((?:[^']|'')+)'|([^!]+))!/u;
const bare = (at: string): string => at.replace(SHEET, "").replaceAll("$", "");

/** The cell or range a refusal is about, as the core names it; null when it names none. */
function about(r: RefusalReason): string | null {
  if (r.code === "fill_would_overwrite") return r.cells[0]?.at ?? null;
  if ("at" in r && typeof r.at === "string") return r.at;
  return "range" in r && typeof r.range === "string" ? r.range : null;
}

/** The sheet of the cell a refusal is about, where it names one: `'Night shift'!C3` is on Night shift. */
export function sheetNamed(r: RefusalReason): string | null {
  const m = SHEET.exec(about(r) ?? "");
  return m === null ? null : (m[1]?.replaceAll("''", "'") ?? m[2] ?? null);
}

/**
 * The item a refusal names, by its place in the call, by the cell it is about, by an address no sheet has, or by the
 * sheet its formula reads that the book lacks; null when it names none.
 */
export function itemNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (items.length === 1) return 0;
  if (r.code === "sheet_not_found") {
    const k = items.findIndex((x) => readsSheet(x, r.sheet));
    return k < 0 ? null : k;
  }
  if (r.code === "address_malformed") {
    const k = items.findIndex((x) => addressesOf(x).includes(r.given));
    return k < 0 ? null : k;
  }
  if (r.code === "invalid_input") {
    const m = /^(\w+)\[(\d+)\]/u.exec(r.issues[0]?.path ?? "");
    if (m === null) return null;
    const same = items.flatMap((x, k) => (x.field === m[1] ? [k] : []));
    return same[Number(m[2])] ?? null;
  }
  const named = about(r);
  if (named === null) return null;
  const cell = parseA1(bare(named).split(":")[0] ?? "");
  if (!cell.ok) return null;
  const k = items.findIndex((x) => {
    const at = x.wire["at"] ?? x.wire["range"];
    const p = typeof at === "string" ? parseA1(at) : null;
    const a = p?.ok === true ? p.range : null;
    return (
      a !== null &&
      cell.range.top >= a.top &&
      cell.range.top <= a.bottom &&
      cell.range.left >= a.left &&
      cell.range.left <= a.right
    );
  });
  return k < 0 ? null : k;
}

const TAB_VERBS = ["rename", "move", "delete", "hide", "unhide", "open", "after"] as const;

/**
 * The sheet op a refusal of book.md's sheet ops is about, which it names by a sheet and no place: the last op that
 * gives a name no sheet can take, the first that names a sheet the book lacks, the hide or delete of the last sheet
 * shown; null for any other refusal. The call goes again without it, since the ops after it name sheets by what the
 * ops before them in the same call gave.
 */
function tabNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (items.length === 1) return 0;
  const is = (x: unknown, name: string): boolean =>
    typeof x === "string" && x.toLowerCase() === name.toLowerCase();
  const k =
    r.code === "sheet_name_invalid"
      ? items.findLastIndex((i) => is(i.wire["add"], r.name) || is(i.wire["to"], r.name))
      : r.code === "sheet_not_found"
        ? items.findIndex((i) => TAB_VERBS.some((v) => is(i.wire[v], r.sheet)))
        : r.code === "last_visible_sheet"
          ? items.findLastIndex((i) => is(i.wire["hide"], r.sheet) || is(i.wire["delete"], r.sheet))
          : -1;
  return k < 0 ? null : k;
}

/**
 * The call's items without the one refused, `k`, and without the look a refused link was to have. The sheet ops after a sheet op refused name the book as it is without
 * it: the sheet a refused rename would have named by its old name, and a sheet placed after one not added after the
 * sheet that one was placed after.
 */
function without(items: readonly Item[], k: number): Item[] {
  const gone = items[k]?.edit;
  const rest = items.filter((x, j) => j !== k && (gone?.kind !== "note" || x.edit !== gone));
  if (gone?.kind !== "tab") return rest;
  const { rename, to, add, after } = gone.item;
  const [name, instead] = rename === undefined ? [add, after] : [to, rename];
  if (name === undefined || instead === undefined) return rest;
  const verbs = rename === undefined ? (["after"] as const) : TAB_VERBS;
  return rest.map((i) => {
    const named = verbs.filter((v) => i.wire[v] === name);
    if (named.length === 0) return i;
    return { ...i, wire: { ...i.wire, ...Object.fromEntries(named.map((v) => [v, instead])) } };
  });
}

/** The item a no_change answer names by its place, when the call holds one list; a lone item always. */
export function unchangedNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (r.code !== "no_change") return null;
  if (items.length === 1) return 0;
  const one = items.every((i) => i.field === items[0]?.field);
  return one && r.index < items.length ? r.index : null;
}

/** The item of a call its refusal is about, by what the core names in one of its kind; null when it names none. */
export function lineNamed(tool: Call["tool"], r: RefusalReason, items: readonly Item[]): number | null {
  if (tool !== "batch" && tool !== "sheet.tabs") return itemNamed(r, items);
  const op = opNamed(r as RefusalReason & Record<string, unknown>, items.length);
  return tool === "batch" ? op : (tabNamed(r, items) ?? op);
}

/** A refusal every line of a call would get: of its sheet, which is protected, no worksheet or not in the book. */
const ofSheet = (r: RefusalReason, call: Call): boolean =>
  r.code === "protected_sheet" ||
  r.code === "read_only_sheet" ||
  (r.code === "sheet_not_found" && r.sheet === call.sheet);

/**
 * A call's `items` after a refusal of them: those refused, and the parts that go again. It names the item at `k`, and
 * the rest goes again, a run of new rows first without its cells (apart.ts); or none, null: then each half goes again.
 * Sheet ops name sheets by what the ops before them gave, so they are not cut.
 */
export function divided(
  call: Call,
  items: readonly Item[],
  k: number | null,
  r: RefusalReason,
): { readonly out: readonly Item[]; readonly again: readonly (readonly Item[])[] } {
  if (k !== null) {
    const e = items[k]?.edit;
    const bare = e?.kind !== "insert" || e.count === 1 || ofSheet(r, call) ? null : withoutValues(items[k]);
    if (bare !== null) return { out: [], again: [items.with(k, bare)] };
    const rest = e === undefined ? [] : recounted(e, without(items, k));
    return { out: items.slice(k, k + 1), again: rest.length === 0 ? [] : [rest] };
  }
  if (items.length === 1 || call.tool === "sheet.tabs" || ofSheet(r, call)) return { out: items, again: [] };
  const half = Math.ceil(items.length / 2);
  return { out: [], again: [items.slice(0, half), items.slice(half)] };
}
