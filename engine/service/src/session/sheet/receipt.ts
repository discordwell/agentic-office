// A workbook write's receipt facts: each item as it was sent and where it landed with its row's label and its
// column's header, each cell before and after, each structural op in the person's words with the references it
// rewrote, the recalculated values in reading order, and which parts of the file are proven unchanged.
import type {
  RecalcFacts,
  SheetApplied,
  SheetSurfaceFact,
  StructureFact,
} from "@agentic-office/contracts";
import { parseA1, type CellAt, type OpId, type StyleClassId } from "@agentic-office/types";
import { later } from "../../core/later.ts";
import { packageParts } from "../../core/opc/index.ts";
import { regionsOf } from "../../core/regions/index.ts";
import { columnAt, placeOf, sheetOf } from "../../core/sheet-ops/context.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { classLooks } from "./classes.ts";
import type { BatchFacts } from "./phases.ts";
import { structureOf } from "./structure.ts";
import type { SheetCall } from "./types.ts";

type Body = Pick<
  SheetApplied,
  "asked" | "cells" | "structure" | "recalc" | "departures" | "layout" | "charts" | "surfaces"
>;
type Asked = SheetApplied["asked"][number];

/** A cell "Lines!D6" of the model, or null for text that is no cell. */
export function cellNamed(model: WorkbookModel, text: string): CellAt | null {
  const p = parseA1(text);
  if (!p.ok || p.sheet === null) return null;
  const want = p.sheet.toLowerCase();
  const s = model.sheets.find((x) => x.name.toLowerCase() === want);
  return s === undefined ? null : { sheet: s.key, row: p.range.top, col: p.range.left };
}

function askedOf(call: SheetCall, firstOp: OpId, model: WorkbookModel, facts: BatchFacts): Asked[] {
  return call.batch.ops.flatMap((op, k): Asked[] => {
    const id = (firstOp + k) as OpId;
    const sent = call.sent[k] ?? { sent: "", guard: "base_only" as const };
    const mine = facts.cells.filter((c) => c.op === id && c.how === "written");
    if (op.op !== "set_cells" || mine.length === 0)
      return [
        {
          op: id,
          kind: op.op,
          sent: sent.sent,
          landed: sent.sent,
          label: null,
          header: null,
          guard: sent.guard,
        },
      ];
    return mine.map((c) => {
      const place = later(() => {
        const at = cellNamed(model, c.at);
        return at === null ? { label: null, header: null } : placeOf(model, at);
      });
      return {
        op: id,
        kind: op.op,
        sent: sent.sent,
        landed: c.at,
        get label() {
          return place().label;
        },
        get header() {
          return place().header;
        },
        guard: sent.guard,
      };
    });
  });
}

const inRegion = (r: Region, at: CellAt): boolean =>
  at.row >= r.range.top &&
  at.row <= r.range.bottom &&
  at.col >= r.range.left &&
  at.col <= r.range.right;

/** The recalculated cells shown, printed inside regions in reading order, then outside them in reading order. */
function readingOrder(model: WorkbookModel, recalc: RecalcFacts): RecalcFacts {
  if (!recalc.ran) return recalc;
  const place = (text: string): [number, number, number, number] => {
    const at = cellNamed(model, text);
    if (at === null) return [9, 0, 0, 0];
    const sheet = sheetOf(model, at.sheet);
    const tab = model.sheets.findIndex((s) => s.key === at.sheet);
    const inside = sheet !== undefined && regionsOf(sheet, model).some((r) => inRegion(r, at));
    return [tab, inside ? 0 : 1, at.row, at.col];
  };
  const top = later(() =>
    [...recalc.top].sort((a, b) => {
      const [x, y] = [place(a.at), place(b.at)];
      for (let i = 0; i < 4; i++) if ((x[i] ?? 0) !== (y[i] ?? 0)) return (x[i] ?? 0) - (y[i] ?? 0);
      return 0;
    }),
  );
  return {
    ...recalc,
    get top() {
      return top();
    },
  };
}

const NAMED: readonly [RegExp, "styles" | "names" | "charts"][] = [
  [/^\/xl\/styles\.xml$/iu, "styles"],
  [/^\/xl\/workbook\.xml$/iu, "names"],
  [/^\/xl\/(?:charts|drawings)\/[^/]+\.xml$/iu, "charts"],
];

/** Each worksheet by name, the chart, styles and names, and every other part: changed or proven unchanged. */
function surfacesOf(
  model: WorkbookModel,
  changed: ReadonlySet<string>,
  doc: Parameters<typeof packageParts>[0],
): SheetSurfaceFact[] {
  const out: SheetSurfaceFact[] = [];
  const named = new Map<string, boolean>();
  const sheets = new Map<string, SheetModel>();
  for (const s of model.sheets) if (s.part !== null) sheets.set(s.part.toLowerCase(), s);
  for (const p of packageParts(doc)) {
    const was = changed.has(p.name);
    const sheet = sheets.get(p.name.toLowerCase());
    if (sheet !== undefined) {
      out.push(fact({ sheet: sheet.name }, was));
      continue;
    }
    const kind = NAMED.find(([re]) => re.test(p.name))?.[1];
    if (kind !== undefined) named.set(kind, (named.get(kind) ?? false) || was);
    else out.push(fact({ part: p.name }, was));
  }
  for (const kind of ["charts", "styles", "names"] as const)
    if (named.has(kind))
      out.splice(model.sheets.length, 0, fact({ named: kind }, named.get(kind) ?? false));
  return out;
}

function fact(surface: SheetSurfaceFact["surface"], changed: boolean): SheetSurfaceFact {
  return changed
    ? { surface, state: "proven_changed", proof: "cell_diff" }
    : { surface, state: "proven_unchanged", proof: "bytes_equal" };
}

/** What a written cell's class looks like, when it is not its column's own: "$#,##0, bold, italic". */
function looksAt(model: WorkbookModel, text: string, style: StyleClassId): string | null {
  const at = cellNamed(model, text);
  const sheet = at === null ? undefined : sheetOf(model, at.sheet);
  if (at === null || sheet === undefined) return null;
  const col = columnAt(model, sheet, at);
  if (col.data && col.profile?.style === style) return null;
  if (!model.styles.classes.some((x) => x.id === style)) return null;
  return classLooks(model, style).join(", ") || "General";
}

/** The receipt's facts, each worked out as it is first read: a save whose receipt nobody shows reads few of them. */
export function receiptBody(
  call: SheetCall,
  firstOp: OpId,
  before: WorkbookModel,
  after: WorkbookModel,
  doc: Parameters<typeof packageParts>[0],
  facts: BatchFacts,
  parts: readonly string[],
): Body {
  const asked = later(() => askedOf(call, firstOp, after, facts));
  const cells = later(() =>
    facts.cells.map((c) => {
      const looks = looksAt(after, c.at, c.style);
      return {
        op: c.op,
        at: c.at,
        before: c.before,
        after: c.after,
        style: c.style,
        ...(looks === null ? {} : { looks }),
        how: c.how,
      };
    }),
  );
  const structure = later((): StructureFact[] => facts.structure.map((s) => structureOf(before, after, facts, s)));
  const recalc = later(() => readingOrder(after, facts.recalc));
  const surfaces = later(() => surfacesOf(after, new Set(parts), doc));
  return {
    get asked() {
      return asked();
    },
    get cells() {
      return cells();
    },
    get structure() {
      return structure();
    },
    get recalc() {
      return recalc();
    },
    get departures() {
      return facts.departures;
    },
    layout: facts.layout,
    charts: facts.charts,
    ...(facts.cellNotes.length === 0 ? {} : { cellNotes: facts.cellNotes }),
    get surfaces() {
      return surfaces();
    },
  };
}
