// The joined cells of tables whose rows or columns both hands changed, made whole again: a cell that spans others spans
// those that are there now, a new one between them is under it, and one whose spanning cell is gone stands by itself.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, replaceParts } from "../opc/index.ts";
import { A, attr, bool, descendants, int, kid, kids, P } from "../pml/xml.ts";
import { textContent, tokenText } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export interface TableAt {
  readonly part: PartName;
  readonly shape: number;
}
interface Cell {
  readonly el: number;
  readonly across: number;
  readonly down: number;
  readonly left: boolean;
  readonly up: boolean;
  readonly isEmpty: boolean;
}
type Spans = Pick<Cell, "across" | "down" | "left" | "up">;

const cellAt = (t: XmlTokens, el: number): Cell => ({
  el,
  across: int(attr(t, el, "gridSpan")) ?? 1,
  down: int(attr(t, el, "rowSpan")) ?? 1,
  left: bool(attr(t, el, "hMerge"), false),
  up: bool(attr(t, el, "vMerge"), false),
  isEmpty: descendants(t, el, "t", A).every((x) => textContent(t, x).trim() === ""),
});

/** How many cells from the first on one spans: those that say so, and an empty one with such behind it. */
function run(first: number, cells: readonly (Cell | undefined)[], isUnder: (c: Cell) => boolean): number {
  if (first === 1) return 1;
  let n = 1;
  for (let k = 1; k < cells.length; k++) {
    const c = cells[k];
    if (c === undefined) break;
    if (isUnder(c)) n = k + 1;
    else if (!c.isEmpty || !cells.slice(k + 1, first + 1).some((x) => x !== undefined && isUnder(x))) break;
  }
  return n;
}

function wholeSpans(rows: readonly (readonly Cell[])[]): Spans[][] {
  const out: Spans[][] = rows.map((r) => r.map(() => ({ across: 1, down: 1, left: false, up: false })));
  const covered = rows.map((r) => r.map(() => false));
  rows.forEach((row, r) =>
    row.forEach((cell, c) => {
      if (covered[r]?.[c] === true || cell.left || cell.up) return;
      const across = run(cell.across, row.slice(c), (x) => x.left);
      const down = run(cell.down, rows.slice(r).map((x) => x[c]), (x) => x.up);
      for (let y = r; y < r + down; y++)
        for (let x = c; x < c + across; x++) {
          const [line, seen] = [out[y], covered[y]];
          if (line?.[x] === undefined || seen === undefined) continue;
          seen[x] = true;
          line[x] = { across: x === c ? across : 1, down: y === r ? down : 1, left: x > c, up: y > r };
        }
    }),
  );
  return out;
}

const same = (a: Spans, b: Spans): boolean => a.across === b.across && a.down === b.down && a.left === b.left && a.up === b.up;

/** `parted` is told where a cell that spanned others spans none any more. */
function splicesOf(t: XmlTokens, shape: number, parted: () => void): XmlSplice[] {
  const frame = descendants(t, t.root, "graphicFrame", P).find((f) => descendants(t, f, "cNvPr", P).some((c) => Number(attr(t, c, "id")) === shape));
  const tbl = frame === undefined ? undefined : descendants(t, frame, "tbl", A)[0];
  if (tbl === undefined) return [];
  const rows = kids(t, tbl, "tr", A).map((r) => kids(t, r, "tc", A).map((c) => cellAt(t, c)));
  if (!rows.flat().some((c) => c.across > 1 || c.down > 1 || c.left || c.up) || kid(t, tbl, "tblGrid", A) === undefined) return [];
  const whole = wholeSpans(rows);
  return rows.flatMap((row, r) =>
    row.flatMap((cell, c): XmlSplice[] => {
      const now = whole[r]?.[c];
      if (now === undefined || same(cell, now)) return [];
      if (cell.across * cell.down > 1 && now.across * now.down === 1) parted();
      const tag = tokenText(t, cell.el);
      const attrs = [now.across > 1 ? ` gridSpan="${now.across}"` : "", now.down > 1 ? ` rowSpan="${now.down}"` : "", now.left ? ' hMerge="1"' : "", now.up ? ' vMerge="1"' : ""].join("");
      const from = t.start[cell.el] ?? 0;
      return [{ from, to: from + tag.length, text: tag.replace(/\s(?:gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, "").replace(/^<[\w:]+/u, (n) => `${n}${attrs}`) }];
    }),
  );
}

/** `parted`: the parts of the slides on which cells stand apart that were joined, as words came between them. */
export function withWholeSpans(doc: OpenDocument, tables: readonly TableAt[], parted: (part: PartName) => void): { readonly ok: true; readonly doc: OpenDocument } | { readonly ok: false; readonly refusal: PackageRefusal } {
  const edits = [...Map.groupBy(tables, (x) => x.part)].flatMap(([part, of]) => {
    const read = partXml(doc, part);
    if (read?.ok !== true) return [];
    const t = read.xml.tokens;
    const splices = [...new Set(of.map((x) => x.shape))].flatMap((shape) => splicesOf(t, shape, () => parted(part)));
    return splices.length === 0 ? [] : [{ part, text: spliceXml(t.source, splices) }];
  });
  return edits.length === 0 ? { ok: true, doc } : replaceParts(doc, edits);
}
