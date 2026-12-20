// A table line's box and widths. A table is drawn at its rows' own heights and is as wide as its columns: a save moves
// it, sets its columns' widths (`widths 2.00, 3.00 in`, or a new w, which scales the widths it had), and never sizes
// its frame's height, which is named as not written with why while the rest of the line goes, unless the rows take the
// height asked after the save.
import type { InchBox, PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type At, type Change, type Problem } from "./change.ts";
import { WIDTHS } from "./departs.ts";

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
}

/**
 * The box a table's line can write: its x and y. Its w goes as its widths (tableWidths). Its h is its rows' height
 * after the save, a text size, widths or words the same save writes included, which the line then shows (kept-line.ts).
 */
export function tableBox(
  a: string,
  at: At,
  base: PieceNode,
  box: InchBox,
  problems: Problem[],
): InchBox {
  if (base.box === null || base.rows.length === 0) return box;
  const out = { ...box, w: base.box.w, h: base.box.h };
  if (!sameInch(base.box.h, box.h))
    problems.push({
      at,
      why: `{${a}} is a table, drawn at its rows' own heights: a save moves a table and sets its widths, never its frame's height, so its line now shows the h its rows take`,
      height: { table: a, h: box.h },
    });
  return out;
}

/**
 * The problems that stand after a save laid the folder out as `files`: a table's height asked is none where the table's
 * rows take that height after the save, as rows the same save added or a size it set may make them.
 */
export function standing(
  problems: readonly Problem[],
  files: Readonly<Record<string, string>>,
): Problem[] {
  return problems.filter((q) => {
    if (q.height === undefined) return true;
    const head = new RegExp(`^ *\\{${q.height.table}\\} .*? · x \\S+ y \\S+ w \\S+ h ([\\d.]+)`, "mu");
    const h = Object.values(files)
      .map((t) => head.exec(t)?.[1])
      .find((x) => x !== undefined);
    return h === undefined || !sameInch(Number(h), q.height.h);
  });
}

const widthsOf = (p: PieceNode): string | undefined =>
  p.facts.find((f) => f.startsWith("widths "));
const listOf = (fact: string | undefined): number[] | undefined =>
  fact === undefined ? undefined : WIDTHS.exec(fact)?.[1]?.split(", ").map(Number);
const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);
const said = (xs: readonly number[]): string => xs.map((x) => x.toFixed(2)).join(", ");

/** Widths in proportion to `xs` that add up to `w` in hundredths of an inch, the widest taking the rounding. */
function scaled(xs: readonly number[], w: number): number[] {
  const total = sum(xs);
  const out = xs.map((x) => Math.round((x * w * 100) / total) / 100);
  const widest = out.indexOf(Math.max(...out));
  out[widest] = Math.round(((out[widest] ?? 0) + w - sum(out)) * 100) / 100;
  return out;
}

/**
 * A table line's new widths: those its `widths` fact writes, else its old ones scaled to a new w; each column's width,
 * the table as wide as their sum. It counts the columns the save leaves, as the agent's rows have them, since it is
 * sent after a column the same save adds or deletes. A new w the written widths do not add up to is named.
 */
export function tableWidths(
  t: Target,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  const [was, is] = [widthsOf(base), widthsOf(now)];
  const wide = base.box !== null && now.box !== null && !sameInch(base.box.w, now.box.w);
  const w = wide && base.rows.length > 0 ? (now.box?.w ?? null) : null;
  const given = is === undefined || is === was ? null : (listOf(is) ?? []);
  if (given === null && w === null) return [];
  const columns = (now.rows[0] ?? base.rows[0])?.cells.length ?? 0;
  const old = listOf(was);
  const list = given ?? (old?.length === columns && w !== null ? scaled(old, w) : null);
  if (list?.length !== columns) {
    const even = said(Array.from({ length: columns }, () => (w ?? 0) / columns));
    problems.push({
      at,
      why:
        given === null
          ? `{${t.anchor}} is a table, as wide as its columns: write its ${columns} widths, as \`widths ${even} in\``
          : `${q(is ?? "")} is not ${columns} widths: write one width in inches a column, as \`widths 2.00, 3.50 in\``,
    });
    return [];
  }
  if (given !== null && w !== null && !sameInch(sum(given), w))
    problems.push({
      at,
      why: `{${t.anchor}} is as wide as its widths, ${sum(given).toFixed(2)} in, not w ${w.toFixed(2)}: for w ${w.toFixed(2)} write \`widths ${said(scaled(given, w))} in\``,
    });
  const scale = given === null && w !== null ? `, to make it w ${w.toFixed(2)}` : "";
  return [
    change(
      at,
      `{${t.anchor}} columns set to ${said(list)} in${scale}`,
      "deck.table",
      { table: t.anchor, expect: t.expect, widths: list },
      [t.anchor],
      t.slide,
    ),
  ];
}
