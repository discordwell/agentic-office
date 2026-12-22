// Words written into an empty cell take the look its neighbours' words have, so the table still reads as one: the look
// most of the worded cells of its column share, the nearest of them its model; with none there, of its row; with none
// there, of the table. A header row's cell looks to its header's cells alone, and a body's cell to the body's.
import type { Mark } from "@agentic-office/contracts";
import type { PieceModel } from "../../pml/index.ts";
import { agreedOf } from "../agreed-look.ts";
import { givenAt } from "../marks.ts";
import { readPara } from "../para.ts";
import { cellBody, type BodyLoc } from "../units.ts";
import type { DeckWork } from "../work.ts";

type Table = NonNullable<PieceModel["table"]>;
type Place = readonly [row: number, column: number];

/** The paragraph whose look a new one takes, and the marks its line leaves unprinted. */
export interface CellBeside {
  readonly para: ReturnType<typeof readPara>;
  readonly given: readonly Mark[] | null;
}

/** The table's other cells beside one, in the order they are asked: its column's, its row's, the rest, each the nearest first. */
function ringsOf(table: Table, [row, column]: Place): Place[][] {
  const heads = (r: number): boolean => table.flags.firstRow && r === 0;
  const all = table.rows
    .flatMap((r, i) => r.cells.map((_, k): Place => [i, k]))
    .filter(([r, c]) => heads(r) === heads(row) && (r !== row || c !== column));
  const near = (at: Place): number => Math.abs(at[0] - row) + Math.abs(at[1] - column);
  const sorted = all.sort((a, b) => near(a) - near(b));
  return [
    sorted.filter(([, c]) => c === column),
    sorted.filter(([r]) => r === row),
    sorted.filter(([r, c]) => r !== row && c !== column),
  ];
}

/** The first of the paragraphs whose look most of them have. */
function usual(paras: readonly CellBeside[]): CellBeside | null {
  const looks = paras.map((x) => JSON.stringify(agreedOf([x.para])));
  const times = (look: string): number => looks.filter((l) => l === look).length;
  const most = Math.max(0, ...looks.map(times));
  return paras.find((_, i) => times(looks[i] ?? "") === most) ?? null;
}

/** What words in the empty cell `loc` take their look from; null outside a table, or in one with no words. */
export function cellBeside(w: DeckWork, loc: BodyLoc): CellBeside | null {
  const { cell, piece } = loc;
  if (cell === null || piece?.table == null) return null;
  const { table } = piece;
  for (const ring of ringsOf(table, cell)) {
    const worded = ring.flatMap(([r, c]): CellBeside[] => {
      const body = table.rows[r]?.cells[c]?.text;
      const k = body?.paragraphs.findIndex((p) => p.runs.some((x) => x.kind === "text" && x.text.trim() !== "")) ?? -1;
      const model = body?.paragraphs[k];
      const at = model === undefined ? null : cellBody(w.bound, loc.slide, loc.index, loc.path, piece, [r, c]);
      if (model === undefined || at === null) return [];
      return [{ para: readPara(w.plan.tokens(loc.part), model.src.token), given: givenAt(w, at, k) }];
    });
    const like = usual(worded);
    if (like !== null) return like;
  }
  return null;
}
