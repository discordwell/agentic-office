// What a table's line shows of its cells: its column widths, the cells' own fills and the cells whose text colour is
// not their row's, as drawn (a theme colour through its modifiers, so `bg2` at half its lightness reads 808080, not
// bg2, since a contrast check needs the colour drawn), and the cells merged across columns or rows,
// which the rows print as a cell and empty ones after it. A save writes the colours (diff-cells.ts).
import type { PieceView } from "@agentic-office/contracts";
import { widthsFact } from "@agentic-office/contracts/deck-view";
import type { ColorRef } from "@agentic-office/types";
import {
  drawColor,
  type ColorContext,
  type PieceModel,
  type TextBody,
} from "../../core/pml/index.ts";

type Xml = (part: string) => string;
type Color = Parameters<typeof drawColor>[0];

const isRef = (v: string): v is ColorRef =>
  /^(?:dk[12]|lt[12]|tx[12]|bg[12]|accent[1-6]|hlink|folHlink)$/u.test(v);

/** A colour as drawn, RRGGBB, after its theme slot's colour if it names one: "808080 (bg2)". */
function drawn(c: Color | null | undefined, ctx: ColorContext | null): string | null {
  if (c === undefined || c === null || ctx === null || "system" in c) return null;
  const { rgb } = drawColor(c, ctx);
  return "slot" in c ? `${rgb} (${c.slot})` : rgb;
}

/** A cell's own fill as a colour, from its a:tcPr, its borders' fills left out; "none", or null when it has none. */
export function cellFill(cellXml: string): Color | "none" | null {
  const pr = (
    /<(?:\w+:)?tcPr\b[^>]*(?:\/>|>([\s\S]*?)<\/(?:\w+:)?tcPr>)/u.exec(cellXml)?.[1] ?? ""
  ).replace(/<(?:\w+:)?ln\w*\b[\s\S]*?<\/(?:\w+:)?ln\w*>/gu, "");
  if (/<(?:\w+:)?noFill\b/u.test(pr)) return "none";
  const solid = /<(?:\w+:)?solidFill>\s*(<[\s\S]*?)<\/(?:\w+:)?solidFill>/u.exec(pr)?.[1];
  return solid === undefined ? null : colorIn(solid);
}

/**
 * The a:srgbClr or a:schemeClr an XML fragment starts with, with its modifiers, as a colour; null for any other start.
 * A solid fill's colour, and a slide background reference's.
 */
export function colorIn(fragment: string): Color | null {
  const m =
    /^\s*<(?:\w+:)?(srgbClr|schemeClr) val="([^"]+)"\s*(?:\/>|>([\s\S]*?)<\/(?:\w+:)?\1>)/u.exec(
      fragment,
    );
  if (m === null) return null;
  const mods = [...(m[3] ?? "").matchAll(/<(?:\w+:)?(\w+) val="(-?\d+)"/gu)].map(
    (x) => `${x[1] ?? ""}=${x[2] ?? ""}`,
  );
  const val = m[2] ?? "";
  if (m[1] === "srgbClr") return { rgb: val.toUpperCase(), mods };
  return isRef(val) ? { slot: val, mods } : null;
}

type Rows = readonly (readonly (string | null)[])[];

const usualOf = (row: readonly (string | null)[]): string | null => {
  const counts = new Map<string | null, number>();
  for (const v of row) counts.set(v, (counts.get(v) ?? 0) + 1);
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
};

/** A cell's one colour of words, null where its words state none, or more than one; undefined for a cell with no words. */
type Inks = readonly (readonly (string | null | undefined)[])[];

/**
 * The cells whose words have a colour that is not their row's: in a row where some cell's words state none, each that
 * states one, else each unlike the row's most common.
 */
function odd(rows: Inks, anchors: PieceView["table"]): string[] {
  const out: string[] = [];
  rows.forEach((row, r) => {
    const colour = usualOf(row.map((v) => v ?? null));
    const [own, bare] = [row.filter((v) => v === colour).length, row.filter((v) => v == null).length];
    const usual = row.includes(null) || bare >= own ? null : colour;
    row.forEach((v, c) => {
      const a = anchors?.[r]?.[c]?.anchor;
      if (v !== usual && v != null && a !== undefined) out.push(`{${a}} ${v}`);
    });
  });
  return out;
}

/**
 * The cells' own fills: a row whose every cell has one as `row 2 X`, then its cells unlike it; in any other row each
 * cell that has one. A rebrand needs a row of typed fills seen, which odd() leaves out as the row's own.
 */
function fillEntries(rows: Rows, anchors: PieceView["table"]): string[] {
  return rows.flatMap((row, r) => {
    const cell = (v: string | null, c: number): string[] => {
      const a = anchors?.[r]?.[c]?.anchor;
      return v === null || a === undefined ? [] : [`{${a}} ${v}`];
    };
    if (row.includes(null)) return row.flatMap(cell);
    const usual = usualOf(row);
    return [
      `row ${r + 1} ${usual ?? ""}`,
      ...row.flatMap((v, c) => (v === usual ? [] : cell(v, c))),
    ];
  });
}

const runsOf = (body: TextBody | null): TextBody["paragraphs"][number]["runs"] =>
  body?.paragraphs.flatMap((x) => x.runs) ?? [];

/** Each merged cell by its anchor, with the columns and rows it spans. */
function merged(t: NonNullable<PieceModel["table"]>, anchors: PieceView["table"]): string[] {
  return t.rows.flatMap((row, r) =>
    row.cells.flatMap((c, k) => {
      const a = anchors?.[r]?.[k]?.anchor;
      if (a === undefined || (c.gridSpan <= 1 && c.rowSpan <= 1)) return [];
      const span = [
        ...(c.gridSpan > 1 ? [`${c.gridSpan} columns`] : []),
        ...(c.rowSpan > 1 ? [`${c.rowSpan} rows`] : []),
      ];
      return [`{${a}} across ${span.join(" and ")}`];
    }),
  );
}

/** A table's facts: its widths, the cells unlike their row as drawn, and its merged cells. */
export function cellFacts(
  p: PieceModel,
  v: PieceView,
  xml: Xml,
  ctx: ColorContext | null,
): string[] {
  const t = p.table;
  if (t === null) return [];
  const widths = widthsFact(t.cols.map((c) => c / 914_400));
  if (v.table === null || t.rows.length !== v.table.length) return [widths];
  const fills = t.rows.map((r) =>
    r.cells.map((c) => {
      const f = cellFill(xml(c.src.part).slice(c.src.from, c.src.to));
      return f === "none" || f === null ? f : drawn(f, ctx);
    }),
  );
  const texts = t.rows.map((r) =>
    r.cells.map((c) => {
      const cs = [
        ...new Set(
          runsOf(c.text).flatMap((x) => (x.kind === "math" ? [] : [drawn(x.props.color, ctx)])),
        ),
      ];
      return cs.length === 0 ? undefined : cs.length === 1 ? (cs[0] ?? null) : null;
    }),
  );
  const [f, x, joined] = [fillEntries(fills, v.table), odd(texts, v.table), merged(t, v.table)];
  return [
    widths,
    ...(f.length === 0 ? [] : [`cell fills ${f.join(", ")}`]),
    ...(x.length === 0 ? [] : [`cell text ${x.join(", ")}`]),
    ...(joined.length === 0 ? [] : [`merged cells ${joined.join(", ")}`]),
  ];
}
