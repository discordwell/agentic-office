// The words of a cell that an accepted cell merge joins to the one above it. No program shows what a cell holds that
// goes on with the one above, so its words go to the end of the cell they are joined to, as Word joins cells, and an
// empty paragraph stays in their place. A bookmark or a comment with its other end in another cell keeps this end there.
import type { Named } from "../../wml/index.ts";
import { child, children, collect, wVal } from "../../wml/index.ts";
import { decodeText, TOKEN, type XmlSplice } from "../../xml/index.ts";
import { MARKERS, openMarkers, source } from "./merges.ts";
import type { Range } from "./taken.ts";
import { wAt } from "./xml.ts";

/** One cell's words on their way up. */
export interface TakenUp {
  readonly splices: readonly XmlSplice[];
  /** What goes up, and where it goes in. */
  readonly from: Range;
  readonly at: number;
  /** The empty paragraph of the cell above that they take the place of. */
  readonly gone: Range | null;
  /** The words, a bar between paragraphs. */
  readonly words: string;
}

const props = (n: Named, el: number, pr: string, name: string): number => {
  const at = child(n, el, pr);
  return at < 0 ? -1 : child(n, at, name);
};
const counted = (n: Named, el: number, none: number): number => {
  const value = el < 0 ? Number.NaN : Number.parseInt(wVal(n, el) ?? "", 10);
  return Number.isNaN(value) ? none : value;
};

/** The cell of each row of the table around `tc` that starts at the column `tc` starts at, -1 for none, and its row. */
function columnOf(n: Named, tc: number): { readonly cells: readonly number[]; readonly row: number } {
  const up = (from: number, name: string): number => {
    let at = n.t.parent[from] ?? -1;
    while (at >= 0 && n.name[at] !== name) at = n.t.parent[at] ?? -1;
    return at;
  };
  const table = up(tc, "w:tbl");
  const rows = (table < 0 ? [] : collect(n, table, "w:tr")).map((tr) => {
    let column = counted(n, props(n, tr, "w:trPr", "w:gridBefore"), 0);
    return collect(n, tr, "w:tc").map((cell) => {
      const at = column;
      column += Math.max(1, counted(n, props(n, cell, "w:tcPr", "w:gridSpan"), 1));
      return { cell, at };
    });
  });
  const row = rows.findIndex((r) => r.some((c) => c.cell === tc));
  const column = rows[row]?.find((c) => c.cell === tc)?.at;
  return { cells: rows.map((r) => r.find((c) => c.at === column)?.cell ?? -1), row };
}

const mergeOf = (n: Named, tc: number): "restart" | "continue" | null => {
  const at = tc < 0 ? -1 : props(n, tc, "w:tcPr", "w:vMerge");
  return at < 0 ? null : wVal(n, at) === "restart" ? "restart" : "continue";
};

const contentOf = (n: Named, tc: number): Range => {
  const first = children(n, tc).find((c) => n.name[c] !== "w:tcPr");
  const to = n.t.start[n.t.pair[tc] ?? tc] ?? 0;
  return { from: first === undefined ? to : (n.t.start[first] ?? 0), to };
};

/** The elements that start in a range, by their tokens. */
function* within(n: Named, tc: number, r: Range): Generator<number> {
  for (let i = tc; i < (n.t.pair[tc] ?? tc); i++)
    if (n.t.kind[i] !== TOKEN.end && n.name[i] !== undefined && (n.t.start[i] ?? 0) >= r.from) yield i;
}

const BARE = new Set(["w:rPr", "w:lastRenderedPageBreak"]);
/** Whether a cell holds anything a reader would see: a run with more than its look, a table, an equation. */
function holds(n: Named, tc: number): boolean {
  for (const i of within(n, tc, contentOf(n, tc))) {
    const name = n.name[i] ?? "";
    if (name === "w:tbl" || name.startsWith("m:")) return true;
    if (name === "w:r" && children(n, i).some((c) => !BARE.has(n.name[c] ?? ""))) return true;
  }
  return false;
}

/** Whether all a cell holds is one paragraph with nothing in it: no control or mark, though a reader would see none. */
function isEmptyLine(n: Named, tc: number): boolean {
  const [p, ...more] = children(n, tc).filter((c) => n.name[c] !== "w:tcPr");
  if (p === undefined || more.length > 0 || n.name[p] !== "w:p") return false;
  return !holds(n, tc) && children(n, p).every((c) => n.name[c] === "w:pPr" || n.name[c] === "w:r");
}

function wordsIn(n: Named, tc: number): string {
  const lines: string[] = [];
  for (const i of within(n, tc, contentOf(n, tc))) {
    if (n.name[i] === "w:p") lines.push("");
    if (n.name[i] !== "w:t" || n.t.kind[i] !== TOKEN.start) continue;
    const raw = n.t.source.slice(n.t.start[i + 1] ?? 0, n.t.start[n.t.pair[i] ?? i] ?? 0);
    lines.push((lines.pop() ?? "") + decodeText(raw));
  }
  return lines.filter((x) => x.trim() !== "").join(" | ");
}

function takenUp(n: Named, tc: number, top: number): TakenUp {
  const from = contentOf(n, tc);
  const all = [...within(n, tc, from)];
  const open = openMarkers(n, all.filter((i) => MARKERS.has(n.name[i] ?? "")));
  const left = open.map((m) => ({ from: n.t.start[m] ?? 0, xml: source(n, m) }));
  let [text, at] = ["", from.from];
  for (const m of left) {
    text += n.t.source.slice(at, m.from);
    at = m.from + m.xml.length;
  }
  text += n.t.source.slice(at, from.to);
  const p = wAt(n.t, tc).el("p");
  const stays = left.length === 0 ? `<${p}/>` : `<${p}>${left.map((m) => m.xml).join("")}</${p}>`;
  const over = contentOf(n, top);
  const gone = isEmptyLine(n, top) ? over : null;
  return {
    splices: [
      { from: gone?.from ?? over.to, to: over.to, text },
      { ...from, text: stays },
    ],
    from,
    at: over.to,
    gone,
    words: wordsIn(n, tc),
  };
}

/**
 * What an accepted merge of cell `tc` takes up: its own words where it goes on with a cell above, else those of the
 * first cell below that goes on with it and holds any; null where nothing is left to take up.
 */
export function wordsJoined(n: Named, tc: number): TakenUp | null {
  const { cells, row } = columnOf(n, tc);
  let top = row;
  while (top > 0 && mergeOf(n, cells[top] ?? -1) === "continue") top--;
  const over = cells[top] ?? -1;
  if (mergeOf(n, over) !== "restart") return null;
  let end = top + 1;
  while (mergeOf(n, cells[end] ?? -1) === "continue") end++;
  const under = top === row ? cells.slice(top + 1, end) : [tc];
  const cell = under.find((c) => holds(n, c));
  return cell === undefined ? null : takenUp(n, cell, over);
}
