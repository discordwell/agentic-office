// Which edit of a call asked for a change of its result: one of the change's own kind on its cells, or on its sheet.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { SheetMap } from "@agentic-office/service/core/book-pairs";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { placedAt } from "@agentic-office/service/folder/xlsx";
import { landing } from "@agentic-office/service/core/refs";
import { parseA1, type Area, type SheetKey } from "@agentic-office/types";
import type { Compared } from "./changes.ts";
import type { WithCuts } from "./cuts.ts";
import type { BookChange } from "./types.ts";
import { movesOf, type Moves } from "./moves.ts";

/** One sheet in both files, with where the save's own inserts and deletes left its lines. */
export interface Pair {
  readonly was: SheetModel;
  readonly now: SheetModel;
  readonly moves: Moves;
}

/** What a change is of, by the first word of its item (core/book-pairs itemOf). */
type Kind = "cell" | "added" | "removed" | "order" | "sheet" | "sheet added" | "sheet removed" | "place" | "opens" | "looks" | "widths" | "heights" | "hidden-cols" | "hidden-rows" | "merges" | "filter" | "colours" | "lists" | "links" | "notes" | "tables" | "charts";
const kindOf = (item: string): string => /^sheet (?:added|removed)\b/u.exec(item)?.[0] ?? /^\S+/u.exec(item)?.[0] ?? "";

interface Ask {
  readonly edit: number;
  readonly kinds: readonly Kind[];
  /** Its sheet in the file given back and in the one given; null where it has none there. */
  readonly now: string | null;
  readonly was: string | null;
  /** The cells it names in each; null for all of the sheet. */
  readonly areas: readonly Area[] | null;
  readonly stood: readonly Area[] | null;
  /** Only what lies in those cells whole is of it: a rule that lost some of its cells to it follows. */
  readonly whole?: true;
}
type Change = Pick<BookChange, "kind" | "sheet" | "cells" | "followed" | "holds" | "held" | "line">;

const isWithin = (a: Area, b: Area): boolean => a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right;
const meets = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const sizeOf = (areas: readonly Area[] | null): number => (areas === null ? Infinity : areas.reduce((n, a) => n + (a.bottom - a.top + 1) * (a.right - a.left + 1), 0));
const parsed = (cells: string): Area | null => {
  const p = parseA1(cells);
  return p.ok ? p.range : null;
};
const areasIn = (cells: string): Area[] => cells.split(" ").flatMap((c) => parsed(c) ?? []);
/** Of so many rows each is followed through a sort. */
const MOST = 5_000;
const RULES: Readonly<Record<string, Kind>> = { conditional: "colours", validation: "lists", filter: "filter", merge: "merges" };

function asksOf(written: readonly SheetEdit[], editOf: (e: SheetEdit) => number | undefined, pairs: readonly Pair[], mapOf: (now: SheetModel) => SheetMap | undefined): Ask[] {
  const out: Ask[] = [];
  const sorted = new Set(written.flatMap((e) => (e.kind === "sort" ? [e.sheet] : [])));
  for (const e of written) {
    const edit = editOf(e);
    if (edit === undefined) continue;
    const ask = (kinds: readonly Kind[], more: Partial<Ask>): void => void out.push({ edit, kinds, now: null, was: null, areas: null, stood: null, ...more });
    if (e.kind === "tab") {
      const { add, to, rename, move, hide, unhide, open, delete: gone } = e.item;
      if (add !== undefined) ask(["sheet added"], { now: add });
      if (gone !== undefined) ask(["sheet removed"], { was: gone });
      const name = to ?? rename ?? move ?? hide ?? unhide;
      const own = pairs.find((p) => p.was.name === name || p.now.name === name)?.now.name ?? name ?? null;
      if (name !== undefined) ask(move === undefined ? ["sheet"] : ["place", "sheet"], { now: own });
      if (open !== undefined) ask(["opens"], {});
      continue;
    }
    const pair = pairs.find((p) => p.was.name === e.sheet || p.now.name === e.sheet);
    const on = { now: pair?.now.name ?? e.sheet, was: pair?.was.name ?? e.sheet };
    const map = pair !== undefined && (sorted.has(pair.was.name) || sorted.has(pair.now.name)) ? mapOf(pair.now) : undefined;
    const led = (a: Area | null): Area[] => {
      if (a === null || pair === undefined) return a === null ? [] : [a];
      // In a list that the call sorts too, each cell went with its row.
      if (map !== undefined && a.bottom - a.top < MOST) return Array.from({ length: a.bottom - a.top + 1 }, (_, k) => map.rows.to(a.top + k)).flatMap((row) => { const [left, right] = [map.cols.to(a.left), map.cols.to(a.right)]; return row === null || left === null || right === null ? [] : [{ top: row, bottom: row, left, right }]; });
      const to = pair.moves.area(a);
      return to === null ? [] : [to];
    };
    const both = (areas: readonly Area[], isLate = false): Pick<Ask, "now" | "was" | "areas" | "stood"> => ({ ...on, areas: isLate ? areas : areas.flatMap(led), stood: areas });
    switch (e.kind) {
      case "set":
      case "note": {
        const under = e.under === undefined ? null : parsed(placedAt(e, written.filter((l) => "sheet" in l && l.sheet === e.sheet)) ?? "");
        const cells = e.under === undefined ? both(areasIn(e.at)) : { ...on, areas: under === null ? [] : [under], stood: [] };
        // A day brings its format, and a link its colour and its line.
        ask(e.kind === "set" ? ["cell", "added", "removed", "looks"] : e.link === true ? ["links", "looks"] : ["notes"], cells);
        break;
      }
      case "fill":
        ask(["cell", "added", "removed", "looks"], both(areasIn(e.range)));
        break;
      case "insert":
      case "delete": {
        const isRows = e.axis === "rows";
        const span = (a: number, z: number): Area => (isRows ? { top: a, bottom: z, left: 1, right: Infinity } : { top: 1, bottom: Infinity, left: a, right: z });
        if (e.kind === "delete") ask(["removed"], { ...on, areas: [], stood: [span(e.first, e.last)] });
        else {
          const next = (isRows ? pair?.moves.row(e.after + 1) : pair?.moves.col(e.after + 1)) ?? e.after + 1 + e.count;
          ask(["added", "cell"], { ...on, areas: [span(next - e.count, next - 1)], stood: [] });
        }
        break;
      }
      case "sort":
        ask(["order", "cell"], both([{ top: e.op.rows[0], bottom: e.op.rows[1], left: e.op.cols[0], right: e.op.cols[1] }], true));
        break;
      case "look": {
        const { width, table } = e.target;
        const isLook = Object.keys(e.target).some((k) => k !== "range" && k !== "width" && k !== "table");
        const at = both(areasIn(e.target.range), e.late === true);
        if (width !== undefined) ask(["widths"], at.areas === null ? at : { ...at, areas: at.areas.map((a) => ({ ...a, top: 1, bottom: Infinity })) });
        if (table !== undefined) ask(["tables", "looks"], at);
        if (isLook) ask(["looks"], at);
        break;
      }
      case "lines":
        ask("height" in e.set ? ["heights"] : [e.axis === "rows" ? "hidden-rows" : "hidden-cols"], both(e.spans.map((s) => (e.axis === "rows" ? { top: s.first, bottom: s.last, left: 1, right: Infinity } : { top: 1, bottom: Infinity, left: s.first, right: s.last }))));
        break;
      case "rule":
        ask([RULES[e.rule.kind] ?? "colours"], both(e.rule.to.length > 0 ? [...e.rule.to] : [...e.rule.from], e.late === true));
        break;
      case "chart":
        ask(["charts"], on);
        break;
      case "view":
        ask(["sheet"], on);
        break;
    }
  }
  return out;
}

/** Where edits took cells and put them, with all that lay on them. */
const cutsOf = (cuts: WithCuts["cuts"], pairs: readonly Pair[]): Ask[] =>
  cuts.flatMap(({ k: edit, cut }) => {
    const on = (key: SheetKey, area: Area): Ask[] => pairs.flatMap((p) => { const now = p.was.key === key ? p.moves.area(area) : null; return now === null ? [] : [{ edit, kinds: ["cell", "added", "removed", "order", "looks", "merges", "links", "notes", "colours", "lists", "tables", "filter"] as const, now: p.now.name, was: p.was.name, areas: [now], stood: [area], whole: true as const }]; });
    return [...on(cut.to, landing(cut)), ...on(cut.sheet, cut.area)];
  });

/** Tells the edit of each change, given in the order of the list, and all the edits that had a part in one. */
export class Asked {
  /** Every edit that a change is of, alone or with others. */
  readonly did: Set<number> = new Set();
  /** By the edit that a change names, those that are told with it: what several edits wrote in a new row is one change. */
  readonly together: Map<number, Set<number>> = new Map();
  readonly #asks: readonly Ask[];
  readonly #nowOf: ReadonlyMap<string, string>;
  readonly #named: ReadonlyMap<string, number>;

  /** `mapOf`: where the lines of a sheet of the file given back are from. */
  constructor(x: Pick<Compared, "written" | "editOf" | "cuts" | "named">, pairs: readonly Pair[], mapOf: (now: SheetModel) => SheetMap | undefined) {
    this.#asks = [...asksOf(x.written, x.editOf, pairs, mapOf), ...cutsOf(x.cuts, pairs)];
    this.#named = x.named;
    for (const { k } of x.cuts) this.did.add(k);
    this.#nowOf = new Map(pairs.map((p) => [p.was.name, p.now.name]));
  }

  edit(item: string, c: Change): number | undefined {
    const kind = kindOf(item);
    const name = kind === "name" ? this.#named.get(c.line.replace(/^names:/u, "").toLowerCase()) : undefined;
    if (name !== undefined) this.did.add(name);
    if (kind === "name") return name;
    const areas = c.cells === null ? null : areasIn(c.cells);
    const isGone = c.kind === "removed";
    // A table is told as a name, which is on no sheet.
    const isOn = (a: Ask): boolean => c.sheet === null || (isGone ? a.was === c.sheet || a.now === this.#nowOf.get(c.sheet) : a.now === c.sheet) || kind === "opens";
    const isThere = (a: Ask): boolean => {
      const own = isGone ? a.stood : a.areas;
      if (a.whole === true && areas !== null && kind !== "order" && kind !== "added" && kind !== "removed") return areas.every((y) => (own ?? []).some((x) => isWithin(y, x)));
      if (a.whole === true && kind !== "order") return [...c.holds, ...c.held].some((h) => { const at = parsed(h.cell); return at !== null && (own ?? []).some((x) => isWithin(at, x)); });
      return own === null || areas === null || own.some((x) => areas.some((y) => meets(x, y)));
    };
    // What only follows from a value is no part of a sort of its rows.
    const all = this.#asks.filter((a) => (a.kinds as readonly string[]).includes(kind) && isOn(a) && isThere(a) && !(c.followed === true && kind === "cell" && a.kinds[0] === "order"));
    // The one that names the fewest cells is the one that means them; of two alike, one that no change is of yet, and the last written over a cell.
    const least = Math.min(...all.map((a) => sizeOf(a.areas)));
    const near = all.filter((a) => sizeOf(a.areas) === least);
    const isLast = kind === "cell" || kind === "added";
    const one = near.find((a) => !this.did.has(a.edit)) ?? near[0];
    const own = isLast ? near.at(-1) : one;
    if (own === undefined) return undefined;
    this.did.add(own.edit);
    // What other edits wrote in a row that is new is told with the row, its looks too. Widths and a sheet's line are one
    // change, whichever edits made it.
    const others = kind === "added" ? this.#asks.filter((a) => a.areas !== null && isOn(a) && isThere(a)) : ["widths", "heights", "sheet", "place", "looks", "tables"].includes(kind) ? all : [];
    const together = this.together.get(own.edit) ?? new Set([own.edit]);
    for (const { edit } of others) {
      this.did.add(edit);
      together.add(edit);
    }
    this.together.set(own.edit, together);
    return own.edit;
  }
}

export const pairsOf = (before: readonly SheetModel[], after: readonly SheetModel[], written: readonly SheetEdit[]): Pair[] => {
  const lines = written.filter((e) => e.kind === "insert" || e.kind === "delete");
  return after.flatMap((now): Pair[] => {
    const was = before.find((b) => b.key === now.key);
    return was === undefined ? [] : [{ was, now, moves: movesOf(lines.filter((l) => l.sheet === was.name || l.sheet === now.name)) }];
  });
};
