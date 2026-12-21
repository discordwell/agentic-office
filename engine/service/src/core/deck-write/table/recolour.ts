// color_cell: a cell of the grid put in the colours of another cell of the deck, its own fill and its words' own, or
// in none of its own (cell-colours.ts), its words, borders and all else as they are. The colours are those the batch
// read, so two cells may take each other's, and a new row still copies the look a cell had.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId } from "@agentic-office/types";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { DeckWork } from "../work.ts";
import { cellIn, coloursOf, lookElsewhere, PLAIN } from "./cell-colours.ts";
import type * as G from "./grid.ts";
import { declarationsAt } from "./text-size.ts";

interface Colouring {
  readonly grid: G.Grid;
  readonly t: XmlTokens;
  readonly a: string;
  readonly op: OpId;
  readonly piece: { readonly src: { readonly token: number } };
  readonly changes: string[];
}

export function cellColoured(
  w: DeckWork,
  h: Colouring,
  op: { readonly anchor: AnchorId; readonly like: AnchorId | null },
  [r, c]: readonly [number, number],
  index: number,
): RefusalReason | null {
  const row = h.grid.rows[r];
  const cell = row?.cells[c];
  if (row === undefined || cell === undefined) return null;
  const from = op.like === null ? null : lookElsewhere(w, op.like, h.a, `ops[${index}].like[0]`);
  if (from !== null && "code" in from) return from;
  const xml = cellIn(cell.xml, h.a, declarationsAt(h.t, h.piece.src.token), from === null ? PLAIN : coloursOf(from));
  if (xml === cell.xml) return { code: "no_change", index, why: "already_formatted" };
  row.cells[c] = { ...cell, xml };
  w.declare({ op: h.op, anchor: op.anchor, kind: "cell", text: null, box: null });
  h.changes.push(`"${cell.text}" ${from === null ? "with no fill of its own" : `in the colours of {${op.like ?? ""}}`}`);
  return null;
}
