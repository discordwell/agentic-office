// What a save changed: the changes that `compare` finds between the file given and the one given back, each with the edit
// that asked for it, and why a formula of it has no value.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { diffBooks } from "@agentic-office/service/core/book-pairs";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { placedAt } from "@agentic-office/service/folder/xlsx";
import { parseA1, type Area } from "@agentic-office/types";
import { changesOf as told, movedOf } from "../book-pairs/changes.ts";
import type { Reason } from "../types.ts";
import { addressOf, cellsSaid, meets } from "./address.ts";
import { movesOf, type Moves } from "./moves.ts";
import type { InMemory } from "./session.ts";
import type { BookChange, BookMoved, BookPart } from "./types.ts";

export interface Compared {
  readonly before: InMemory;
  readonly after: InMemory;
  /** The edits the save wrote. */
  readonly written: readonly SheetEdit[];
  readonly editOf: (e: SheetEdit) => number | undefined;
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: ReadonlyMap<string, Reason>;
}

/** One sheet in both files, with where the save's own inserts and deletes left its lines. */
interface Pair {
  readonly was: SheetModel;
  readonly now: SheetModel;
  readonly moves: Moves;
}

export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[] } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const lines = x.written.filter((e) => e.kind === "insert" || e.kind === "delete");
  const pairs = after.sheets.flatMap((s): Pair[] => {
    const old = before.sheets.find((b) => b.key === s.key);
    return old === undefined ? [] : [{ was: old, now: s, moves: movesOf(lines.filter((l) => l.sheet === old.name || l.sheet === s.name)) }];
  });
  const d = diffBooks(before, after);
  const asked = askedIn(x, pairs);
  const changes = told(d).map(({ followed: _, empty, ...c }): BookChange => {
    const edit = asked(c);
    const why = c.sheet === null || c.cells === null ? undefined : x.empty.get(addressOf(c.sheet, c.cells));
    const none = c.part === "cells" && c.kind !== "removed" ? (why ?? empty) : undefined;
    return { ...c, ...(none === undefined ? {} : { empty: none }), ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  return { changes, moved: movedOf(d) };
}

/** Which edit asked for a change: the one that names its cells or its line. */
function askedIn(x: Compared, pairs: readonly Pair[]): (c: Pick<BookChange, "kind" | "part" | "line" | "sheet" | "cells" | "holds">) => number | undefined {
  const cells = new Map<string, number>();
  const valued: { readonly sheet: string; readonly area: Area; readonly edit: number }[] = [];
  const places: { readonly part: BookPart; readonly sheet: string | null; readonly area: Area | null; readonly gone: boolean; readonly edit: number }[] = [];
  /** Where edits emptied cells of the file given: what is gone is told by where it stood. */
  const stood: { readonly sheet: string; readonly area: Area; readonly edit: number }[] = [];
  for (const e of x.written) {
    const edit = x.editOf(e);
    if (edit === undefined) continue;
    if (e.kind === "tab") {
      const { add, to, rename, move, hide, unhide, open, delete: gone } = e.item;
      const name = add ?? to ?? rename ?? move ?? hide ?? unhide ?? open ?? gone ?? null;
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
    const was = pair?.was.name ?? e.sheet;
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
        if (e.kind === "set") {
          put(to);
          const at = e.under === undefined ? parsed(e.at) : null;
          if (at !== null) stood.push({ sheet: was, area: at, edit });
        } else places.push({ part: "cells", sheet, area: to, gone: false, edit });
        break;
      }
      case "fill":
        put(area(e.range));
        stood.push(...[parsed(e.range)].flatMap((a) => (a === null ? [] : [{ sheet: was, area: a, edit }])));
        break;
      case "insert":
      case "delete": {
        const rows = e.axis === "rows";
        const span = (a: number, z: number): Area => (rows ? { top: a, bottom: z, left: 1, right: Infinity } : { top: 1, bottom: Infinity, left: a, right: z });
        if (e.kind === "delete") places.push({ part: "cells", sheet: was, area: span(e.first, e.last), gone: true, edit });
        else {
          const next = (rows ? moves?.row(e.after + 1) : moves?.col(e.after + 1)) ?? e.after + 1 + e.count;
          places.push({ part: "cells", sheet, area: span(next - e.count, next - 1), gone: false, edit });
        }
        break;
      }
      case "sort":
        places.push({ part: "cells", sheet, area: { top: e.op.rows[0], bottom: e.op.rows[1], left: e.op.cols[0], right: e.op.cols[1] }, gone: false, edit });
        break;
      case "look":
        places.push({ part: "looks", sheet, area: parsed(e.target.range), gone: false, edit });
        break;
      case "lines":
        places.push({ part: "looks", sheet, area: null, gone: false, edit });
        break;
      case "rule":
        places.push({ part: e.rule.kind === "merge" ? "looks" : "rules", sheet, area: null, gone: false, edit });
        break;
      case "chart":
        places.push({ part: "charts", sheet, area: null, gone: false, edit });
        break;
      case "view":
        places.push({ part: "sheets", sheet, area: null, gone: false, edit });
        break;
    }
  }
  const nowOf = new Map(pairs.map((p) => [p.was.name, p.now.name]));
  return (c) => {
    const area = c.cells === null ? null : parsed(c.cells);
    const gone = c.kind === "removed" && /^(?:\d+:\d+|[A-Z]+:[A-Z]+)$/u.test(c.cells ?? "");
    if (c.kind === "removed" && c.part === "cells" && !gone && !isBesideName(c.line) && area !== null) return stood.findLast((p) => p.sheet === c.sheet && meets(p.area, area))?.edit;
    if (c.part === "cells" && !isBesideName(c.line) && c.cells !== null) {
      const own = cells.get(`${c.sheet}!${c.cells}`) ?? c.holds.map((h) => cells.get(`${h.sheet}!${h.cell}`)).find((k) => k !== undefined);
      if (own !== undefined) return own;
    }
    // The look a value brought with it, as a day its format, is of the edit that wrote the value.
    const asked = places.find(
      (p) => p.part === c.part && (p.sheet === c.sheet || (c.kind === "removed" && c.sheet !== null && p.sheet === nowOf.get(c.sheet))) && (c.part !== "cells" || p.gone === gone) && (p.area === null || area === null || meets(p.area, area)),
    )?.edit;
    if (asked !== undefined || c.part !== "looks" || area === null) return asked;
    return valued.find((v) => v.sheet === c.sheet && meets(v.area, area))?.edit;
  };
}
const isBesideName = (line: string): boolean => /^(?:note|link):/u.test(line);
const parsed = (cells: string | null): Area | null => {
  const p = cells === null ? null : parseA1(cells);
  return p?.ok === true ? p.range : null;
};
