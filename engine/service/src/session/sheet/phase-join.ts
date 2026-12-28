// A batch's join_rows ops (core/refs/join.ts), on the book its line operations left: each names rows of the draft that
// book holds, as the cells written before it are there.
import type { RefusalReason, SheetEffect, StructureFact } from "@agentic-office/contracts";
import type { CellAt, JoinRows, OpId, PartName } from "@agentic-office/types";
import { joinRows } from "../../core/refs/join.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";

export interface JoinPhase {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  /** The formula cells that grew, each with the op that grew it. */
  readonly grown: readonly { readonly op: OpId; readonly at: CellAt }[];
  readonly seeds: readonly CellAt[];
  readonly structure: readonly StructureFact[];
}

export function joinPhase(
  start: SheetDraft,
  ops: readonly { readonly op: JoinRows; readonly id: OpId; readonly index: number }[],
  filter: boolean,
): JoinPhase | { readonly reason: RefusalReason; readonly index: number } {
  let out: JoinPhase = { book: start, parts: [], grown: [], seeds: [], structure: [] };
  for (const { op, id, index } of ops) {
    const j = joinRows(out.book, op, id, index, filter);
    if ("refused" in j) return { reason: j.refused, index };
    out = {
      book: j.book,
      parts: [...out.parts, ...j.edits.map((e) => e.part)],
      grown: [...out.grown, ...j.grown.map((at) => ({ op: id, at }))],
      seeds: [...out.seeds, ...j.seeds],
      structure: [...out.structure, j.fact],
    };
  }
  return out;
}

type Layout = NonNullable<SheetEffect["layout"]>;

/** `laid` with the print set-up of each sheet whose print area took joined rows, as the joins left it. */
export function withPrintAreas(laid: Layout, was: SheetDraft, joined: SheetDraft): Layout {
  const grown = joined.model.sheets.filter((s) => {
    const before = was.model.sheets.find((x) => x.key === s.key);
    return before !== undefined && before.print.page.area !== s.print.page.area;
  });
  return grown.reduce<Layout>((out, { key, print }) => {
    const own = out.find((l) => l.sheet === key) ?? { sheet: key, widths: [] };
    return [...out.filter((l) => l !== own), { ...own, print: own.print ?? print }];
  }, laid);
}
