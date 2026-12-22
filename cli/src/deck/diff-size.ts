// The text size a piece's line gives, `text N pt`, compared with the base: one set, a table's through its cells, one a
// chart's line takes none of, and one deleted alone, which the line not written says stays.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, type At, type Change, type Problem } from "./change.ts";
import { noSize, TEXT_SIZE } from "./departs.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { nothingToSize } from "./new-piece.ts";
import { isEmpty } from "./placeholder-form.ts";
import { putsBack } from "./put-back.ts";

/** A piece line's new `text N pt`: its text's size. */
export function sizeChange(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const size = (p: PieceNode): string | undefined => p.facts.find((f) => /^text \d/u.test(f));
  const [was, is] = [size(base), size(now)];
  // A size deleted alone takes none away: the text keeps it, which the line not written says.
  if (is === undefined && was !== undefined && base.chart === null && !putsBack(base, now))
    problems.push({
      at,
      why: `{${a}} stays ${was}: a deleted size sets none; write \`text N pt\` on its line with the size it should have`,
    });
  if (is === undefined || is === was) return [];
  if (isEmpty(base) && isEmpty(now)) {
    problems.push({ at, why: `{${a}} is empty, and ${nothingToSize(base.label, is)}` });
    return [];
  }
  if (base.chart !== null) {
    problems.push({
      at,
      why: `{${a}} is a chart: each of its texts has its size on its \`text size:\` line, as \`legend 18 pt\``,
    });
    return [];
  }
  const pt = TEXT_SIZE.exec(is)?.[1];
  if (pt === undefined) {
    problems.push({ at, why: noSize(is, "text 24 pt") });
    return [];
  }
  const said = `{${a}} text set to ${pt} pt`;
  // A table's text is its cells': deck.table sets each and sizes the rows to it.
  if (base.rows.length > 0)
    return [
      change(
        at,
        said,
        "deck.table",
        { table: a, expect: c.names.get(a) ?? "", size: Number(pt) },
        [a],
        c.slide,
      ),
    ];
  return [
    change(
      at,
      said,
      "deck.style",
      {
        set: { size: Number(pt) },
        targets: [{ anchor: a, expect: c.names.get(a) ?? "" }],
        departure: true,
      },
      [a],
      c.slide,
    ),
  ];
}
