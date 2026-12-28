// The pieces of a sheet's rows that a change of lines leaves as they are: none of their cells moves, and their formulas
// name no line that does. A row put in at the end of a long list reaches its last piece and no other.
import type { SheetKey } from "@agentic-office/types";
import type { LineChange } from "../formula/index.ts";
import { once, type CellRows } from "../sml/index.ts";
import type { Change } from "./span.ts";
import { areaOfText } from "./sheet-xml.ts";

/** The last row that formulas of a piece name; 0 for none, and Infinity where their texts do not say. */
const lastNamed = (p: CellRows): number =>
  once(p, "last row named", [], () => {
    const { columns: c, forms } = p;
    if (c === undefined || forms === undefined) return Infinity;
    let last = 0;
    for (const { parsed, rows } of forms.keys()) last = !parsed || rows === null ? Infinity : Math.max(last, rows.fixed, c.bottom + rows.down);
    for (const f of c.formulas.values())
      for (const x of [f.ref, f.r1, f.r2]) if (x !== undefined) last = Math.max(last, areaOfText(x)?.bottom ?? Infinity);
    return last;
  });

/** Whether no formula of a piece names cells, or whole columns, by their letters. */
const isWithoutColumns = (p: CellRows): boolean =>
  once(p, "without columns", [], () => p.forms !== undefined && [...p.forms.keys()].every((f) => f.parsed && f.rows !== null && !f.isByColumn));

type Lines = Pick<LineChange, "sheet" | "axis" | "at"> & { readonly grow?: Change["grow"] };

/** Whether the changes, one after the other, leave each cell of the piece where it is and each formula as it reads. */
export const isUnreached = (p: CellRows, sheet: SheetKey, changes: readonly Lines[]): boolean =>
  changes.every((c) => {
    if (c.axis === "col") return c.sheet !== sheet && isWithoutColumns(p);
    const [bottom, named] = [p.columns?.bottom ?? Infinity, lastNamed(p)];
    // A span that ends right above new rows may grow over them (span.ts).
    return (c.sheet !== sheet || bottom < c.at) && named < Math.min(c.at, c.grow?.last ?? Infinity);
  });
