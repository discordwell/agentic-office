// The cells a reference text in a kept part reads: a chart's c:f, a shape's textlink, a control's link, a pivot
// cache's source. A name or a table is followed to its cells; another workbook's cells are not this workbook's. null
// means the text cannot be placed, and the part is then scanned as opaque.
import { MAX_COLS, MAX_ROWS, type SheetKey } from "@agentic-office/types";
import { readFormula, type FormulaRef, type SheetNames } from "../formula/index.ts";
import type { DefinedName, SheetArea, TableModel } from "./model.ts";

export interface RefWorld {
  readonly names: SheetNames;
  /** Tab order. */
  readonly order: readonly SheetKey[];
  readonly defined: readonly DefinedName[];
  readonly tables: readonly TableModel[];
}

function tableArea(world: RefWorld, name: string | null): SheetArea[] | null {
  const t =
    name === null
      ? undefined
      : world.tables.find((x) => x.name.toLowerCase() === name.toLowerCase());
  if (t === undefined) return null;
  const { sheet, ...range } = t.range;
  return [{ sheet, range }];
}

function nameAreas(
  world: RefWorld,
  ref: Extract<FormulaRef, { kind: "name" }>,
  host: SheetKey | null,
  depth: number,
): SheetArea[] | null {
  const lower = ref.name.toLowerCase();
  const scoped = ref.sheet ?? host;
  const found =
    world.defined.find(
      (d) => d.name.toLowerCase() === lower && d.scope === scoped && scoped !== null,
    ) ??
    (ref.sheet === null
      ? world.defined.find((d) => d.name.toLowerCase() === lower && d.scope === null)
      : undefined);
  if (found !== undefined) return areasOf(world, found.formula, found.scope, depth + 1);
  return ref.sheet === null ? tableArea(world, ref.name) : null;
}

function threeD(
  world: RefWorld,
  ref: Extract<FormulaRef, { kind: "three_d" }>,
): SheetArea[] | null {
  const a = world.order.indexOf(ref.sheets[0]);
  const b = world.order.indexOf(ref.sheets[1]);
  if (a === -1 || b === -1) return null;
  return world.order
    .slice(Math.min(a, b), Math.max(a, b) + 1)
    .map((sheet) => ({ sheet, range: ref.range }));
}

function refAreas(
  world: RefWorld,
  ref: FormulaRef,
  host: SheetKey | null,
  depth: number,
): SheetArea[] | null {
  switch (ref.kind) {
    case "cell":
    case "range": {
      const sheet = ref.sheet ?? host;
      return sheet === null ? null : [{ sheet, range: ref.range }];
    }
    case "whole_rows":
    case "whole_cols": {
      const sheet = ref.sheet ?? host;
      if (sheet === null) return null;
      const rows = ref.kind === "whole_rows";
      const range = rows
        ? { top: ref.first, left: 1, bottom: ref.last, right: MAX_COLS }
        : { top: 1, left: ref.first, bottom: MAX_ROWS, right: ref.last };
      return [{ sheet, range }];
    }
    case "three_d":
      return threeD(world, ref);
    case "name":
      return depth > 8 ? null : nameAreas(world, ref, host, depth);
    case "structured":
      return tableArea(world, ref.table);
    case "external":
      return [];
  }
}

/** The cells a formula text reads, with no "=", unqualified references on `host`. */
export function areasOf(
  world: RefWorld,
  text: string,
  host: SheetKey | null,
  depth = 0,
): SheetArea[] | null {
  const r = readFormula(text.replace(/^=/u, ""), world.names);
  if (!r.parsed) return null;
  const out: SheetArea[] = [];
  for (const ref of r.refs) {
    const a = refAreas(world, ref, host, depth);
    if (a === null) return null;
    out.push(...a);
  }
  return out;
}
