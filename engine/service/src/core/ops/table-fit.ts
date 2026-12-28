// How a new table fits the document it joins. Its style and borders are those of the document's tables: the table
// style most of them use, and a model table's own borders; with no table, a table style the file defines and no table
// uses (spareTableStyle), else light single lines. Its cells read like
// the model table's cells: their paragraph style with no indent, their face and size. Its columns fill the text
// width, each column's share from its longest text or as stated, and none narrower than its longest word. Its header
// row reads like the model's first row: that row's fill, face and marks.
import { letterEm, UNSPACED } from "../fit/index.ts";
import type { CellLook, RunItem } from "../revisions/write/index.ts";
import {
  effectiveProps,
  facesDrawn,
  indented,
  styleBorders,
  styleParaProps,
  type Faces,
  type StyleSheet,
} from "../styles/index.ts";
import type { Named, Piece, WBlock, WDoc, WPara, WTable } from "../wml/index.ts";
import { child, children } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

/** A new table's cell look, with what the widths and the receipt need: the text's size and typefaces. */
export interface FitLook {
  readonly cell: CellLook;
  /** The header row's cells: their look and their fill, as tcPr markup; null with no model table. */
  readonly head: { readonly cell: CellLook; readonly props: string } | null;
  readonly points: number;
  readonly faces: Faces;
}

const blocksOf = (b: WBlock): readonly WBlock[] =>
  b.k === "tbl"
    ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks))
    : b.k === "sdt"
      ? b.blocks
      : [];

export function tablesIn(blocks: readonly WBlock[], out: WTable[]): WTable[] {
  for (const b of blocks) {
    if (b.k === "tbl") out.push(b);
    tablesIn(blocksOf(b), out);
  }
  return out;
}

const isTableStyle = (sheet: StyleSheet, id: string): boolean =>
  sheet.byId.get(id)?.type === "table";

/** The table style most of the body's tables use, else null. */
export function documentTableStyle(wdoc: WDoc): string | null {
  const counts = new Map<string, number>();
  for (const t of tablesIn(wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [], []))
    if (t.styleId !== null && isTableStyle(wdoc.sheet, t.styleId))
      counts.set(t.styleId, (counts.get(t.styleId) ?? 0) + 1);
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

/** Word's own table styles, by name: Normal Table, which every table starts from, and Table Grid. */
const WORD_TABLES = new Set(["normal table", "table normal", "table grid"]);

export const isWordTable = (sheet: StyleSheet, id: string): boolean =>
  WORD_TABLES.has((sheet.byId.get(id)?.name ?? id).toLowerCase()) ||
  id === "TableNormal" ||
  id === "TableGrid";

/**
 * The first table style the file defines for its own tables (not Word's, nor its default table style) that no table
 * uses yet, as a template ships one, and that draws lines, so a new table in it is seen; null for none.
 */
export function spareTableStyle(wdoc: WDoc): string | null {
  const used = new Set(wdoc.stories.flatMap((s) => tablesIn(s.blocks, [])).map((t) => t.styleId));
  const { sheet } = wdoc;
  const drawn = (id: string): boolean =>
    Object.values(styleBorders(sheet, id)).some((e) => e.val !== "nil" && e.val !== "none");
  for (const s of sheet.byId.values())
    if (s.type === "table" && s.id !== sheet.defaultTable && !isWordTable(sheet, s.id))
      if (!used.has(s.id) && drawn(s.id)) return s.id;
  return null;
}

/** The table a new one in `blocks` copies its look from: the first of style `style`, else the first. */
export function modelTable(blocks: readonly WBlock[], style: string | null): WTable | null {
  const all = tablesIn(blocks, []).filter((t) => t.rows.length > 0);
  return all.find((t) => style !== null && t.styleId === style) ?? all[0] ?? null;
}

/** The first paragraph of a body cell that holds text, header rows passed over, with that text's first piece. */
type TextPiece = Extract<Piece, { readonly k: "text" }>;

export function modelText(table: WTable): { para: WPara; piece: TextPiece } | null {
  const rows = [...table.rows.filter((r) => !r.header), ...table.rows.filter((r) => r.header)];
  for (const row of rows)
    for (const cell of row.cells)
      for (const b of cell.blocks) {
        if (b.k !== "p") continue;
        const piece = b.pieces.find((x): x is TextPiece => x.k === "text" && x.text.trim() !== "");
        if (piece !== undefined) return { para: b, piece };
      }
  return null;
}

const FACE = new Set(["w:rFonts", "w:sz", "w:szCs", "w:lang"]);
/** A header cell's run elements a new header row takes: its face, and the marks and colour that set it apart. */
const HEAD = new Set([...FACE, "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:color"]);

/** The face and size elements of run `run`'s w:rPr, as markup; `names`: the elements to take. */
function faceOf(n: Named, run: number, names: ReadonlySet<string> = FACE): RunItem[] {
  return children(n, child(n, run, "w:rPr"))
    .filter((c) => names.has(n.name[c] ?? ""))
    .map((c) => {
      const r = elementRange(n.t, c);
      return { name: n.name[c] ?? "", xml: n.t.source.slice(r.from, r.to) };
    });
}

/** How a new header row looks: like the model's first row, its first text's style, face and marks, its first cell's fill. */
function headOf(sheet: StyleSheet, n: Named, model: WTable | null): FitLook["head"] {
  const row = model?.rows[0];
  const first = row?.cells[0];
  if (row === undefined || first === undefined) return null;
  const para = row.cells
    .flatMap((c) => c.blocks)
    .find(
      (b): b is WPara =>
        b.k === "p" && b.pieces.some((x) => x.k === "text" && x.text.trim() !== ""),
    );
  const piece = para?.pieces.find((x): x is TextPiece => x.k === "text" && x.text.trim() !== "");
  const shd = child(n, child(n, first.at, "w:tcPr"), "w:shd");
  const style = para?.styleId ?? null;
  return {
    cell: {
      style,
      run: piece === undefined ? [] : faceOf(n, piece.run, HEAD),
      flush: indented(styleParaProps(sheet, style)),
    },
    props: shd < 0 ? "" : n.t.source.slice(elementRange(n.t, shd).from, elementRange(n.t, shd).to),
  };
}

/**
 * A header row set no smaller than the body it heads: its size raised to `half` where the model's header is smaller
 * (and read as a header set too small).
 */
function noSmaller(head: FitLook["head"], half: number): FitLook["head"] {
  const sz = head?.cell.run.find((r) => r.name === "w:sz");
  const now = sz === undefined ? NaN : Number(/:val="(\d+)"/u.exec(sz.xml)?.[1]);
  if (head === null || !(now < half)) return head;
  const run = head.cell.run.map((r) =>
    r.name === "w:sz" || r.name === "w:szCs"
      ? { ...r, xml: r.xml.replace(/(:val=")\d+/u, `$1${half}`) }
      : r,
  );
  return { ...head, cell: { ...head.cell, run } };
}

/**
 * How a new table's cells look: like the model table's first body cell with text (its style, face and size), else in
 * the default paragraph style; in either, no indent. `n`: the part the model table is in, the new table's own.
 */
export function cellLookOf(
  sheet: StyleSheet,
  n: Named,
  model: WTable | null,
  tableStyle: string | null,
): FitLook {
  const found = model === null ? null : modelText(model);
  const style = found?.para.styleId ?? null;
  const props =
    found?.piece.props ??
    effectiveProps(
      sheet,
      style ?? sheet.defaultParagraph,
      null,
      {},
      {
        style: tableStyle,
        conditions: [],
      },
    );
  const half = Number(props.sz ?? "20");
  return {
    cell: {
      style,
      run: found === null ? [] : faceOf(n, found.piece.run),
      flush: indented(styleParaProps(sheet, style)),
    },
    head: noSmaller(headOf(sheet, n, model), half),
    points: Number.isFinite(half) && half > 0 ? half / 2 : 10,
    faces: facesDrawn(props),
  };
}

/** `total` shared by `weights`, in whole twentieths of a point that add up to it. */
export function shares(given: readonly number[], total: number): number[] {
  const weights = given.some((w) => w > 0) ? given : given.map(() => 1);
  const sum = weights.reduce((a, b) => a + b, 0);
  let before = 0;
  return weights.map((_, k) => {
    const to = Math.round((total * weights.slice(0, k + 1).reduce((a, b) => a + b, 0)) / sum);
    const width = to - before;
    before = to;
    return width;
  });
}

/** Each column's weight from its longest text, held between 4 and 40 characters so no column starves or swamps. */
export function contentWeights(rows: readonly (readonly string[])[]): number[] {
  const columns = rows[0]?.length ?? 0;
  return Array.from({ length: columns }, (_, k) =>
    Math.min(40, Math.max(4, ...rows.map((r) => Math.round(widthOf(r[k] ?? ""))))),
  );
}

/** A character's width in ems, wide enough for bold text in a proportional face (inference, not measured). */
const EM_PER_CHAR = 0.6;
/** The most letters of Chinese or Japanese a column keeps on one line, a name or a term; of a longer text, HELD. */
const WHOLE = 8;
const HELD = 4;

/** A text's length in characters of EM_PER_CHAR, an East Asian letter as many as it is wide. */
const widthOf = (text: string): number =>
  Array.from(text).reduce((w, c) => w + Math.max(0, (letterEm(c) ?? 0) / EM_PER_CHAR - 1), text.length);

/** What of a word stands on one line: all of it, or a few letters of a text a line may part between any two. */
function wordWidth(word: string): number {
  const others = word.split(UNSPACED);
  return others.length - 1 <= WHOLE ? widthOf(word) : Math.max(HELD / EM_PER_CHAR, ...others.map(widthOf));
}

/** The default cell margins, left and right, and a little room so a word that just fits stays whole. */
const CELL_ROOM = 2 * 108 + 60;

/** Each column's narrowest width that keeps its longest word on one line, in twentieths of a point. */
export function wordFloors(rows: readonly (readonly string[])[], points: number): number[] {
  const columns = rows[0]?.length ?? 0;
  return Array.from({ length: columns }, (_, k) => {
    const longest = Math.max(
      0,
      ...rows.flatMap((r) => (r[k] ?? "").split(/[\s\-–—/]+/u).map(wordWidth)),
    );
    return Math.ceil(longest * points * EM_PER_CHAR * 20) + CELL_ROOM;
  });
}

/** How far the floors pass `total`, in twentieths of a point; 0 when they fit. */
export const overBy = (floors: readonly number[], total: number): number =>
  Math.max(0, floors.reduce((a, b) => a + b, 0) - total);

/**
 * Floors that do not fit `total`: the widest columns give way, each held to one width so the sum is `total`, and the
 * rest keep their floors. The narrower columns' words stay whole; the widest columns' longest words break.
 */
function givenWay(floors: readonly number[], total: number): number[] {
  const sorted = [...floors].sort((a, b) => a - b);
  let below = 0;
  for (const [k, floor] of sorted.entries()) {
    const cap = Math.floor((total - below) / (sorted.length - k));
    if (cap <= floor) {
      const out = floors.map((f) => Math.min(f, cap));
      let left = total - out.reduce((a, b) => a + b, 0);
      for (let i = 0; left > 0 && i < out.length; i++)
        if ((floors[i] ?? 0) > cap) [out[i], left] = [(out[i] ?? 0) + 1, left - 1];
      return out;
    }
    below += floor;
  }
  return [...floors];
}

/**
 * `total` shared by `weights`, no column under its floor when the floors fit: a column its share leaves under its
 * floor gets the floor, and the rest share what is left, until every share holds. The widths never add up past
 * `total`.
 */
export function fitted(
  weights: readonly number[],
  floors: readonly number[],
  total: number,
): number[] {
  if (overBy(floors, total) > 0) return givenWay(floors, total);
  const fixed = new Set<number>();
  for (;;) {
    const open = weights.flatMap((_, k) => (fixed.has(k) ? [] : [k]));
    const left = total - [...fixed].reduce((a, k) => a + (floors[k] ?? 0), 0);
    const part = shares(
      open.map((k) => weights[k] ?? 0),
      left,
    );
    const short = open.filter((k, j) => (part[j] ?? 0) < (floors[k] ?? 0));
    if (short.length === 0 || open.length === short.length) {
      const out = weights.map((_, k) => floors[k] ?? 0);
      open.forEach((k, j) => (out[k] = short.length === 0 ? (part[j] ?? 0) : (floors[k] ?? 0)));
      return out;
    }
    for (const k of short) fixed.add(k);
  }
}
