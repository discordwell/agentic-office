// The lines a table's cells draw for themselves, as its line shows them: `lines 1 pt 808080` where every side of every
// cell has that line, `lines 1 pt 808080 between rows` where only the sides between two rows have one, and `no lines`
// where each cell states that it draws none. A table whose cells state none shows none: its table style draws them. A
// side is one line whichever of its two cells states it (ECMA-376 Part 1, 21.1.3.17). A save writes these forms
// (cli/src/deck/diff-table-lines.ts); of a table ruled otherwise the line names each look, and a save reads that as it is.
import { drawColor, type ColorContext, type PieceModel } from "../../core/pml/index.ts";
import { colorIn } from "./cells.ts";

const N = String.raw`\d+(?:\.\d+)?`;
const LINES = new RegExp(`^lines (${N}) pt (#?[0-9A-Fa-f]{6}|[a-z]+[12]?|accent[1-6])( between rows)?$`, "u");
export const NO_LINES = "no lines";

/** Whether a fact is one of a table's lines, in any form. */
export const isLines = (fact: string): boolean => fact === NO_LINES || /^lines \S/u.test(fact);

/** What a fact of a table's lines sets; null for one in no form a save writes. */
export interface LinesAsked {
  readonly pt: number;
  readonly color: string;
  /** Between the rows alone, no side of a cell else. */
  readonly between: boolean;
}
export function linesAsked(fact: string): LinesAsked | "none" | null {
  if (fact === NO_LINES) return "none";
  const m = LINES.exec(fact);
  return m === null ? null : { pt: Number(m[1]), color: m[2] ?? "", between: m[3] !== undefined };
}

export const linesText = (l: LinesAsked | "none"): string =>
  l === "none" ? NO_LINES : `lines ${l.pt} pt ${l.color}${l.between ? " between rows" : ""}`;

/** PowerPoint's own width of a line that states none, in points. */
const PLAIN_PT = 0.75;

/**
 * A line of a cell or a shape, `local` its element, `lnL` or `ln`: its width and colour, "none" where it states it draws
 * none, null where it says nothing.
 */
export function sideOf(xml: string, local: string, ctx: ColorContext): string | null {
  const m = new RegExp(`<(?:\\w+:)?${local}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${local}>)`, "u").exec(xml);
  const inside = m?.[2] ?? "";
  if (/<(?:\w+:)?noFill\b/u.test(inside)) return "none";
  const c = colorIn(/<(?:\w+:)?solidFill>\s*(<[\s\S]*?)<\/(?:\w+:)?solidFill>/u.exec(inside)?.[1] ?? "");
  if (c === null || "system" in c) return null;
  const w = /\bw="(\d+)"/u.exec(m?.[1] ?? "")?.[1];
  const pt = w === undefined ? PLAIN_PT : Math.round(Number(w) / 127) / 100;
  if (pt === 0) return "none";
  return `${pt} pt ${"slot" in c && c.mods.length === 0 ? c.slot : drawColor(c, ctx).rgb}`;
}

type Table = NonNullable<PieceModel["table"]>;

/** The sides between two cells and round the table: each what its cells state of it, and whether two rows meet there. */
function sidesOf(t: Table, xml: (r: number, c: number) => string, ctx: ColorContext) {
  const cell = (r: number, c: number) => t.rows[r]?.cells[c];
  const said = (r: number, c: number, local: string): string[] => {
    const s = cell(r, c) === undefined ? null : sideOf(xml(r, c), local, ctx);
    return s === null ? [] : [s];
  };
  const [rows, cols] = [t.rows.length, t.cols.length];
  const down = Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols + 1 }, (_x, c) => ({
      between: false,
      said: cell(r, c)?.hMerge === true ? null : [...said(r, c - 1, "lnR"), ...said(r, c, "lnL")],
    })),
  );
  const across = Array.from({ length: rows + 1 }, (_, r) =>
    Array.from({ length: cols }, (_x, c) => ({
      between: r > 0 && r < rows,
      said: cell(r, c)?.vMerge === true ? null : [...said(r - 1, c, "lnB"), ...said(r, c, "lnT")],
    })),
  );
  // A merged cell has no side inside it.
  return [...down.flat(), ...across.flat()].flatMap((s) => (s.said === null ? [] : [{ between: s.between, said: s.said }]));
}

/** The fact a table's line shows of its cells' own lines; none where they state none. */
export function linesFact(p: PieceModel, xml: (part: string) => string, ctx: ColorContext | null): string[] {
  const t = p.table;
  if (t === null || ctx === null) return [];
  const fact = factOf(t, ctx, (r, c) => {
    const src = t.rows[r]?.cells[c]?.src;
    return src === undefined ? "" : xml(src.part).slice(src.from, src.to);
  });
  return fact === null ? [] : [fact];
}

function factOf(t: Table, ctx: ColorContext, xml: (r: number, c: number) => string): string | null {
  const sides = sidesOf(t, xml, ctx).map((s) => ({ ...s, looks: s.said.filter((x) => x !== "none") }));
  const looks = [...new Set(sides.flatMap((s) => s.looks))];
  const drawn = sides.filter((s) => s.looks.length > 0);
  if (looks.length === 0) return sides.every((s) => s.said.length > 0) ? NO_LINES : null;
  if (looks.length > 1) return `lines ${looks.slice(0, 3).join(", ")}${looks.length > 3 ? ` and ${looks.length - 3} more` : ""}`;
  if (drawn.length === sides.length) return `lines ${looks[0] ?? ""}`;
  const between = sides.filter((s) => s.between);
  return between.length === drawn.length && drawn.every((s) => s.between)
    ? `lines ${looks[0] ?? ""} between rows`
    : `lines ${looks[0] ?? ""} on some sides`;
}
