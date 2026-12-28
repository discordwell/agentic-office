// What changed between the file given and the one given back: the same list that `compare` makes of the two, with what
// only the call knows beside each change: the edit that asked for it, and why a formula has no value.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { diffBooks, thingsOf } from "@agentic-office/service/core/book-pairs";
import type { CellModel, Habits, SheetModel } from "@agentic-office/service/core/sml";
import { placedAt } from "@agentic-office/service/folder/xlsx";
import { parseA1, type Area, type ValueInput } from "@agentic-office/types";
import { changesOf as toldBetween, movedOf } from "../book-pairs/changes.ts";
import type { Reason } from "../types.ts";
import { landing } from "@agentic-office/service/core/refs";
import { addressOf, cellSaid, cellsSaid, meets } from "./address.ts";
import type { WithCuts } from "./cuts.ts";
import { movedIn, movesOf, type Moves } from "./moves.ts";
import type { InMemory } from "./session.ts";
import type { BookChange, BookMoved, BookPart } from "./types.ts";

export interface Compared {
  readonly before: InMemory;
  readonly after: InMemory;
  /** The edits the save wrote. */
  readonly written: readonly SheetEdit[];
  readonly editOf: (e: SheetEdit) => number | undefined;
  /** The cells that edits moved, and where they stand now. */
  readonly cuts: WithCuts["cuts"];
  /** Those of the country whose Excel shows the cells. */
  readonly habits: Habits;
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: (cell: string) => Reason;
}

/** One sheet in both files, with where the edits put its lines. */
interface Pair {
  readonly was: SheetModel;
  readonly now: SheetModel;
  readonly moves: Moves;
}

export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[]; /** The edits that something changed by. */ readonly did: ReadonlySet<number> } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const lines = x.written.filter((e) => e.kind === "insert" || e.kind === "delete");
  const pairs = after.sheets.flatMap((s): Pair[] => {
    const old = before.sheets.find((b) => b.key === s.key);
    return old === undefined ? [] : [{ was: old, now: s, moves: movesOf(old, lines.filter((l) => l.sheet === old.name || l.sheet === s.name)) }];
  });
  const d = diffBooks(before, after, true);
  const told = toldBetween(d, thingsOf(d), x.habits);
  const who = askedIn(x, pairs);
  const asked = withLines(x, pairs, told, told.map((c) => who.asked(c)));
  const changes = told.map((c, k): BookChange => {
    const { followed: _, empty: __, ...own } = c;
    const [edit, why] = [asked[k], whyEmpty(x, c)];
    return { ...own, ...(why === undefined ? {} : { empty: why }), ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  // Where rows go in among others that read alike, the edits know which of them are new, and the files do not say it. A
  // list that was sorted, and cells that were cut, are read from the files.
  const sorted = new Set(x.written.flatMap((e) => (e.kind === "sort" ? [e.sheet] : [])));
  const cut = new Set(x.cuts.flatMap((c) => [c.cut.sheet, c.cut.to]));
  const known = new Map(pairs.filter((p) => !sorted.has(p.was.name) && !sorted.has(p.now.name) && !cut.has(p.was.key)).map((p) => [p.was.name, movedIn(p.was, p.moves)]));
  const moved = [...movedOf(d).filter((m) => m.axis === "sheet" || !known.has(m.sheet)), ...[...known.values()].flat()];
  return { changes, moved, did: new Set([...asked.flatMap((k) => k ?? []), ...told.flatMap((c) => who.wrote(c)), ...x.cuts.map((c) => c.k)]) };
}

/** With each edit that put lines in or took some out, and that none of the changes is put to, at one that is left: rows that read alike are told apart by their place alone. */
function withLines(x: Compared, pairs: readonly Pair[], told: readonly BookChange[], asked: readonly (number | undefined)[]): readonly (number | undefined)[] {
  const out = [...asked];
  for (const e of x.written) {
    // Of two sheets that changed places the files do not say which one was moved.
    if (e.kind === "tab" && e.item.move !== undefined && x.editOf(e) !== undefined && !out.includes(x.editOf(e))) {
      const k = told.findIndex((c, n) => out[n] === undefined && c.part === "sheets" && c.kind === "moved");
      if (k >= 0) out[k] = x.editOf(e);
    }
    const edit = e.kind === "insert" || e.kind === "delete" ? x.editOf(e) : undefined;
    if ((e.kind !== "insert" && e.kind !== "delete") || edit === undefined || out.includes(edit)) continue;
    const sheet = pairs.find((p) => p.was.name === e.sheet || p.now.name === e.sheet)?.now.name ?? e.sheet;
    const free = (is: (c: BookChange) => boolean): number => told.findIndex((c, k) => out[k] === undefined && c.sheet === sheet && is(c));
    const line = free((c) => c.part === "cells" && c.kind === (e.kind === "insert" ? "added" : "removed"));
    const k = line >= 0 ? line : free((c) => c.kind === "format");
    if (k >= 0) out[k] = edit;
  }
  return out;
}

/** Why the one cell of a change has no value, where a formula stands in it or fills it. */
function whyEmpty(x: Compared, c: BookChange): Reason | undefined {
  const at = c.part !== "cells" || c.kind !== "text" || c.now === null || isBesideName(c.line) ? null : parsed(c.cells);
  const cell = at === null ? undefined : x.after.book.model.sheets.find((s) => s.name === c.sheet)?.cells.get(at.top, at.left);
  return cell === undefined || cell.cached !== null || (cell.formula === null && cell.role === "own") ? undefined : x.empty(addressOf(c.sheet ?? "", c.cells ?? ""));
}

function valueKey(c: CellModel | undefined): string | null {
  if (c === undefined) return null;
  const v = c.formula !== null || c.role !== "own" ? c.cached : c.input;
  if (v === null || v.kind === "empty") return null;
  return v.kind === "number" ? `n${v.n}` : v.kind === "text" ? `s${v.s}` : v.kind === "bool" ? `b${v.b}` : v.kind === "error" ? `e${v.e}` : null;
}

/** Which edit asked for a change: the one that names its cells or its line. */
function askedIn(x: Compared, pairs: readonly Pair[]): { asked(c: BookChange): number | undefined; /** Every edit that wrote a cell of the change, as those of a new row. */ wrote(c: BookChange): number[] } {
  const cells = new Map<string, number>();
  const valued: { readonly sheet: string; readonly area: Area; readonly edit: number }[] = [];
  const places: { readonly part: BookPart; readonly sheet: string | null; readonly area: Area | null; readonly cells?: string; /** Only what lies in it whole is of the edit. */ readonly whole?: true; readonly gone: boolean; readonly edit: number }[] = [];
  // A sheet that the call renames is told of by either name.
  const nameNow = new Map(pairs.map((p) => [p.was.name, p.now.name]));
  // Where one edit puts cells and another takes some, what stands there now is of the first.
  for (const side of ["to", "from"] as const)
    for (const { k: edit, cut } of x.cuts) {
      const [key, a] = side === "to" ? [cut.to, landing(cut)] : [cut.sheet, cut.area];
      const pair = pairs.find((p) => p.was.key === key);
      const area = pair?.moves.area(a);
      if (pair !== undefined && area != null) for (const part of ["cells", "looks", "rules"] as const) places.push({ part, sheet: pair.now.name, area, whole: true, gone: false, edit });
    }
  for (const e of x.written) {
    const edit = x.editOf(e);
    if (edit === undefined) continue;
    if (e.kind === "tab") {
      const { add, to, rename, move, hide, unhide, open, delete: gone } = e.item;
      const name = gone ?? add ?? to ?? rename ?? move ?? hide ?? unhide ?? open ?? null;
      places.push({ part: "sheets", sheet: name, area: null, gone: gone !== undefined, edit });
      continue;
    }
    const pair = pairs.find((p) => p.was.name === e.sheet || p.now.name === e.sheet);
    const sheet = pair?.now.name ?? e.sheet;
    const moves = pair?.moves;
    const area = (range: string): Area | null => {
      const p = parseA1(range);
      return p.ok ? (moves === undefined ? p.range : moves.area(p.range)) : null;
    };
    const put = (a: Area | null): void => {
      if (a === null) return;
      valued.push({ sheet, area: a, edit });
      if ((a.bottom - a.top + 1) * (a.right - a.left + 1) === 1) cells.set(`${sheet}!${cellsSaid(a)}`, edit);
      else places.push({ part: "cells", sheet, area: a, gone: false, edit });
    };
    switch (e.kind) {
      case "set":
      case "note": {
        const to = e.under === undefined ? area(e.at) : parsed(placedAt(e, x.written.filter((l) => "sheet" in l && l.sheet === e.sheet)));
        if (e.kind === "set") put(to);
        else places.push({ part: "cells", sheet, area: to, gone: false, edit });
        break;
      }
      case "fill":
        put(area(e.range));
        break;
      case "insert":
      case "delete": {
        const rows = e.axis === "rows";
        const span = (a: number, z: number): Area => (rows ? { top: a, bottom: z, left: 1, right: Infinity } : { top: 1, bottom: Infinity, left: a, right: z });
        if (e.kind === "delete") places.push({ part: "cells", sheet, area: span(e.first, e.last), gone: true, edit });
        else {
          const next = (rows ? moves?.row(e.after + 1) : moves?.col(e.after + 1)) ?? e.after + 1 + e.count;
          places.push({ part: "cells", sheet, area: span(next - e.count, next - 1), gone: false, edit });
        }
        break;
      }
      case "sort": {
        const on = { top: e.op.rows[0], bottom: e.op.rows[1], left: e.op.cols[0], right: e.op.cols[1] };
        // A cell another edit wrote went with its row.
        for (const [key, of] of [...cells]) {
          const p = parsed(key.slice(sheet.length + 1));
          const t = pair?.now;
          if (!key.startsWith(`${sheet}!`) || p === null || t === undefined || !meets(p, on)) continue;
          cells.delete(key);
          const wrote = x.written.find((w) => w.kind === "set" && x.editOf(w) === of && w.at === cellsSaid(p));
          const value = wrote?.kind === "set" ? plainOf(wrote.value) : null;
          const row = t.cells.rowNumbers().find((n) => n >= on.top && n <= on.bottom && valueKey(t.cells.get(n, p.left))?.slice(1) === value);
          if (row !== undefined) cells.set(`${sheet}!${cellSaid(row, p.left)}`, of);
        }
        places.push({ part: "cells", sheet, area: on, gone: false, edit });
        break;
      }
      case "look":
        if (e.target.table !== undefined) places.push({ part: "names", sheet, area: null, gone: false, edit });
        places.push({ part: "looks", sheet, area: e.late === true ? parsed(e.target.range) : area(e.target.range), gone: false, edit });
        break;
      case "lines":
        places.push({ part: "looks", sheet, area: null, gone: false, edit });
        break;
      case "rule":
        for (const a of [...e.rule.to, ...(e.rule.to.length === 0 ? e.rule.from : [])]) {
          const on = e.late === true ? a : (moves?.area(a) ?? a);
          if (e.rule.kind === "filter") places.push({ part: "looks", sheet, area: null, gone: false, edit });
          const cells = e.rule.to.map((x) => cellsSaid(e.late === true ? x : (moves?.area(x) ?? x))).join(" ");
          places.push({ part: e.rule.kind === "merge" ? "looks" : "rules", sheet, area: on, cells, gone: false, edit });
        }
        break;
      case "chart":
        places.push({ part: "charts", sheet, area: null, gone: false, edit });
        break;
      case "view":
        places.push({ part: "sheets", sheet, area: null, gone: false, edit });
        break;
    }
  }
  const wrote = (c: BookChange): number[] => {
    if (c.part !== "cells" || isBesideName(c.line) || c.cells === null) return [];
    const on = c.sheet === null ? null : (nameNow.get(c.sheet) ?? c.sheet);
    return [`${on}!${c.cells}`, ...[...c.holds, ...c.held].map((h) => `${nameNow.get(h.sheet) ?? h.sheet}!${h.cell}`)].flatMap((at) => cells.get(at) ?? []);
  };
  const asked = (c: BookChange): number | undefined => {
    const area = c.cells === null ? null : parsed(c.cells.split(" ")[0] ?? "");
    const on = c.sheet === null ? null : (nameNow.get(c.sheet) ?? c.sheet);
    const [own] = wrote(c);
    if (own !== undefined) return own;
    const lies = (a: Area): boolean => [...c.holds, ...c.held].some((h) => { const at = parsed(h.cell); return at !== null && isWithin(at, a); });
    // The look a value brought with it, as a day its format, is of the edit that wrote the value.
    const here = places.filter(
      (p) =>
        p.part === c.part &&
        (p.sheet === on || p.sheet === c.sheet) &&
        // A rule beside the one asked for grew with the rows it stands on.
        (c.part === "rules" && p.cells !== undefined && c.kind !== "removed" ? p.cells === c.cells : p.area === null || area === null || (p.whole === true ? meets(p.area, area) && (c.kind === "moved" || isWithin(area, p.area) || lies(p.area)) : meets(p.area, area))),
    );
    const isGone = c.kind === "removed" && /^(?:\d+:\d+|[A-Z]+:[A-Z]+)$/u.test(c.cells ?? "");
    const asked = (here.find((p) => c.part !== "cells" || p.gone === isGone) ?? here.find((p) => !p.gone))?.edit;
    if (asked !== undefined || (c.part !== "looks" && c.kind !== "moved") || area === null) return asked;
    return valued.find((v) => v.sheet === on && meets(v.area, area))?.edit;
  };
  return { asked, wrote };
}
const isWithin = (a: Area, b: Area): boolean => a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right;
/** A typed value as valueKey has it, without its kind. */
const plainOf = (v: ValueInput): string | null => (v === null ? null : typeof v === "object" ? String(Object.values(v)[0]) : String(v));
const isBesideName = (line: string): boolean => /^(?:note|link):/u.test(line);
const parsed = (cells: string | null): Area | null => {
  const p = cells === null ? null : parseA1(cells);
  return p?.ok === true ? p.range : null;
};
