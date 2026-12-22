// The cells a batch wrote, where its line and tab items leave them: recalculation's seeds, and what the effect
// declares of each for the guard.
import type { CellInput, SheetEffect } from "@agentic-office/contracts";
import type { CellAt, OpId, XfIndex } from "@agentic-office/types";
import { declared } from "../../core/refs/apply.ts";
import { sheetOf, type CellWrite } from "../../core/sheet-ops/context.ts";
import type { HeadingText } from "../../core/sheet-ops/heading-texts.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import type { LinePhase } from "./batch-facts.ts";

type CellsNow = readonly { readonly w: CellWrite; readonly at: CellAt }[];
export const cellKey = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** The input a phase-3 cell must hold after the batch: what the op wrote, or, when a later phase of the same batch
 * moved or renamed what its formula reads, what the holders left there. */
function inputAfter(next: SheetDraft, w: CellWrite, at: CellAt, later: boolean): CellInput {
  const now = sheetOf(next.model, at.sheet)?.cells.get(at.row, at.col)?.input;
  if (later && w.input?.kind === "formula" && now !== undefined) return now;
  return w.input ?? now ?? { kind: "empty" };
}

/**
 * The cells written, with each heading of a table that became a text as that text: the op that makes a table writes the
 * look of each of its headings, and one of a table the book had goes with the batch's first op. `before`: where a cell
 * of the batch's draft stood before its line items.
 */
export function withHeadings(
  cells: CellsNow,
  headings: readonly HeadingText[],
  first: OpId,
  before: (at: CellAt) => CellAt | null,
): CellsNow {
  const texts = new Map(headings.map((h) => [cellKey(h.at), h]));
  const as = (h: HeadingText) => ({ content: { kind: "text" as const, s: h.text }, input: { kind: "text" as const, s: h.text } });
  const now = cells.map(({ w, at }) => {
    const h = texts.get(cellKey(at));
    texts.delete(cellKey(at));
    return h === undefined ? { w, at } : { w: { ...w, ...as(h) }, at };
  });
  const more = [...texts.values()].map((h) => ({
    w: { op: first, at: before(h.at) ?? h.at, ...as(h), xf: h.xf, how: "written" as const },
    at: h.at,
  }));
  return [...now, ...more];
}

/** The cell writes of every phase, where the batch leaves them. */
export function writesOf(cellsNow: CellsNow, lines: LinePhase | null): CellWrite[] {
  const made = lines?.p5.made ?? [];
  return [
    ...cellsNow.map(({ w, at }) => ({ ...w, at })),
    ...made.flatMap((m): CellWrite[] =>
      m.change.content === undefined
        ? []
        : [
            {
              op: m.op,
              at: m.at,
              content: m.change.content,
              input: m.input,
              xf: m.xf,
              how: "filled",
            },
          ],
    ),
    ...(lines?.p5.payload ?? []),
  ];
}

/** The batch's line phase, and the formula cells its joined rows grew or its headings spelled anew, each with its op. */
interface Grown {
  readonly lines: LinePhase | null;
  readonly joined: readonly { readonly op: OpId; readonly at: CellAt }[];
}

/** Each written cell once, a later phase's word over an earlier one's, with the xf of a format its formula took. */
export function declaredCells(
  next: SheetDraft,
  cellsNow: CellsNow,
  { lines, joined }: Grown,
  grown: readonly CellAt[],
  later: boolean,
  taken: ReadonlyMap<string, XfIndex> | undefined,
): SheetEffect["cells"] {
  const out = new Map<string, SheetEffect["cells"][number]>();
  for (const { w, at } of cellsNow)
    out.set(cellKey(at), { op: w.op, at, input: inputAfter(next, w, at, later), xf: w.xf });
  if (lines !== null)
    for (const d of declared(
      lines.p5.book,
      lines.p5.made,
      lines.p5.payload,
      grown,
      lines.p4.done,
    ))
      out.set(cellKey(d.at), d);
  for (const { op, at } of joined) {
    const c = sheetOf(next.model, at.sheet)?.cells.get(at.row, at.col);
    if (c !== undefined) out.set(cellKey(at), { op, at, input: c.input, xf: c.xf });
  }
  return [...out.values()].map((c) => ({ ...c, xf: taken?.get(cellKey(c.at)) ?? c.xf }));
}
