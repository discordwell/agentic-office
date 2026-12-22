// The cells of an edited table its style draws in other marks than before: the words of a header row, total row, first
// or last column its flags mark, when the header is marked or unmarked, or a row or column comes, goes or moves at an
// edge. No op names such a cell, so each is declared, with the words it holds, to the effect guard, which would take
// its new marks for a change nobody asked for.
import type { AnchorId, OpId } from "@agentic-office/types";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import { styleRun } from "../../pml/index.ts";
import { plainText } from "../../pieces/text.ts";
import type { DeckWork } from "../work.ts";
import type * as G from "./grid.ts";

interface Edited {
  readonly grid: G.Grid;
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly op: OpId;
  readonly header: boolean | null;
}

export function declareRestyled(w: DeckWork, h: Edited): void {
  const was = h.piece.table;
  if (was === null) return;
  const now = { ...was, rows: h.grid.rows, flags: { ...was.flags, firstRow: h.header ?? was.flags.firstRow } };
  const marks = (t: Parameters<typeof styleRun>[1], r: number, c: number): string => {
    const run = styleRun(w.state.deck, t, r, c);
    return `${run?.bold ?? ""} ${run?.italic ?? ""}`;
  };
  const known = new Set<AnchorId | null>(w.facts.declared.map((d) => d.anchor));
  h.grid.rows.forEach((row, r) => {
    row.cells.forEach(({ origin }, c) => {
      if (origin === null || marks(was, ...origin) === marks(now, r, c)) return;
      const paras = was.rows[origin[0]]?.cells[origin[1]]?.text.paragraphs ?? [];
      paras.forEach((p, i) => {
        const [kind, path] = paras.length === 1 ? (["cell", []] as const) : (["paragraph", [i]] as const);
        const anchor = w.bound.anchorOf(h.slide.key, kind, [...h.path, ...origin, ...path]);
        if (anchor !== null && !known.has(anchor)) w.declare({ op: h.op, anchor, kind, text: plainText(p), box: null });
      });
    });
  });
}
