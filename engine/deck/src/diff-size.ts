// The text size a piece's line gives, `text N pt` or `text N–M pt`, compared with the base: words of one size take the
// one given; words of several keep the larger ones larger, most of them at N or the smallest at N and the largest at M,
// and `text N–N pt` sets them all to one. A table's is set through its cells, whose rows are sized to it; a chart's line
// takes none; and one deleted goes from a placeholder (own-looks.ts) and else stays, as the line not written says.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { nothingToSize } from "./new-piece.ts";
import { isPlaced, lookOff, tookOff } from "./own-looks.ts";
import { isEmpty } from "./placeholder-form.ts";
import { putsBack } from "./put-back.ts";
import { noSize, sizeFact, sizesIn, sizeText, TEXT_SIZE } from "./text-size.ts";

/** What a size fact asks: the size and how several take it, in the receipt's words; null with why in `problems`. */
function asked(
  a: string,
  at: At,
  base: PieceNode,
  is: string,
  problems: Problem[],
): { readonly what: string; readonly size: number; readonly upTo?: number | "in proportion" } | null {
  const was = sizeFact(base.facts);
  const one = TEXT_SIZE.exec(was ?? "")?.[1];
  const to = sizesIn(is);
  if (to === null) {
    problems.push({ at, why: noSize(is, base.rows.length > 0 ? "text 14 pt" : "text 24 pt") });
    return null;
  }
  const size = to.from;
  if (to.from !== to.to) {
    const what = `${was ?? "text"} → ${sizeText(to.from, to.to).slice("text ".length)}`;
    if (one === undefined) return { what, size, upTo: to.to };
    const why = `${q(is)} is a smallest and a largest size, and every word of {${a}} is ${one} pt`;
    problems.push({ at, why: `${why}: write one size, as \`text ${size} pt\`` });
    return null;
  }
  if (was !== undefined && one === undefined && !TEXT_SIZE.test(is))
    return { what: `${was} → ${size} pt, one size for all its words`, size };
  // Words typed with their size are new, and each takes it; words that stand keep the larger ones larger.
  const upTo = isEmpty(base) || !TEXT_SIZE.test(is) ? {} : ({ upTo: "in proportion" } as const);
  return { what: `text set to ${size} pt`, size, ...upTo };
}

/** A piece line's new `text N pt`: its text's size. */
export function sizeChange(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const [was, is] = [sizeFact(base.facts), sizeFact(now.facts)];
  // A size taken off a placeholder's line goes, and its layout's holds. Off any other piece's it takes none away: the
  // text keeps it, which the line not written says.
  if (is === undefined && was !== undefined && base.rows.length === 0 && isPlaced(c, base) && tookOff(base, now, "size"))
    return lookOff(c, a, at, base, now, "size");
  if (is === undefined && was !== undefined && base.chart === null && !putsBack(base, now))
    problems.push({
      at,
      why: `{${a}} stays ${was}: a deleted size sets none; write \`text N pt\` on its line with the size it should have`,
    });
  if (is === undefined || is === was) return [];
  // Spaces alone have a size, which the line shows.
  if (isEmpty(base) && isEmpty(now) && was === undefined) {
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
  const ask = asked(a, at, base, is, problems);
  if (ask === null) return [];
  const { what, size, ...several } = ask;
  const expect = c.names.get(a) ?? "";
  // A table's text is its cells': deck.table sets each and sizes the rows to it.
  return base.rows.length > 0
    ? [change(at, `{${a}} ${what}`, "deck.table", { table: a, expect, size, ...several }, [a], c.slide)]
    : [
        change(
          at,
          `{${a}} ${what}`,
          "deck.style",
          { set: { size }, ...several, targets: [{ anchor: a, expect }], departure: true },
          [a],
          c.slide,
        ),
      ];
}
