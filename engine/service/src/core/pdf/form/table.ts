// Labels from a table's shape. `grid`: a widget in a column of three or more widgets aligned on both edges, or two
// under a ruled cell of words aligned with them, one below the next with no line of words between them, labelled by its row's text before the row's first box (else "row n",
// counted in its column's run) and its column's header within HEADER_LINES line heights of the run's first widget,
// joined by " · ". A widget with words of its own takes the grid only when they open a row of two boxes or more whose
// other boxes have none. A row of two boxes on one band is not asked of a widget with no words: a column of
// name lines under one header, or one column of a table whose other columns are signed by hand, is a grid to the person
// too. A button whose own words are an option alone ("No") answers its column's question: "row 1 · (d) No". `cell`:
// other text in the smallest ruled box that holds it.
import type { Rect } from "@agentic-office/types";
import type { Piece } from "./page-text.ts";
import { ITEM, ITEM_ONLY, WRAP_LINES } from "./place-lines.ts";
import {
  found,
  height,
  inside,
  LINE,
  onBand,
  overlapsX,
  type Found,
  type PagePlaces,
  type PlaceWidget,
} from "./place.ts";

/** A column's widgets share both edges within this many points. */
export const ALIGNED = 3;
// A header row is often several lines deep, set above a ruled gap.
export const HEADER_LINES = 8;
/** A button's row stands taller than its box: buttons in a column are one run within this many box heights. */
export const BUTTON_ROWS = 2;

const letters = (text: string): number => text.match(/\p{L}/gu)?.length ?? 0;

/**
 * The run of a column's widgets that holds `w`, top to bottom, each within 1.5 box heights of the one above (a button
 * within BUTTON_ROWS), with no line of words over the column between them: such a line heads the next table.
 */
function contiguous(
  places: PagePlaces,
  col: readonly PlaceWidget[],
  w: PlaceWidget,
): PlaceWidget[] {
  const sorted = [...col].sort((a, b) => a.rect.top - b.rect.top);
  const headed = (above: Rect, below: Rect): boolean =>
    places.pieces.some(
      (p) =>
        letters(p.text) >= 2 &&
        p.rect.top >= above.bottom - 1 &&
        p.rect.bottom <= below.top + 1 &&
        Math.min(p.rect.x1, below.x1) - Math.max(p.rect.x0, below.x0) > 1,
    );
  const runs: PlaceWidget[][] = [];
  for (const o of sorted) {
    const run = runs.at(-1);
    const last = run?.at(-1);
    const close =
      last !== undefined &&
      o.rect.top - last.rect.bottom <= (o.button ? BUTTON_ROWS : 1.5) * height(o.rect) &&
      !headed(last.rect, o.rect);
    if (run !== undefined && close) run.push(o);
    else runs.push([o]);
  }
  return runs.find((run) => run.includes(w)) ?? [];
}

/**
 * Whether a widget below its column's first has a label of its own above it: a line between it and the widget above
 * it in the column. A line over that widget is the column's header, not this one's label.
 */
function ownAbove(places: PagePlaces, col: readonly PlaceWidget[], w: PlaceWidget): boolean {
  const up = col[col.indexOf(w) - 1];
  if (up === undefined) return false;
  const near = places.aboveOf(w)?.pieces.at(-1);
  return near !== undefined && near.rect.top >= up.rect.bottom - 1;
}

/**
 * A widget's grid label. `own`: its own words on its band, which a widget in the first column of a table row has:
 * they are then its row's text, as the grid rule reads a row of two boxes or more. With no second box in the row,
 * such as a line of a return with one amount box, or with words before another box of the row, its own words are its
 * label and there is no grid. `item`: a row's item set before its first box ("iii"), its row's text. `option`: a
 * button's own option word, which answers its column.
 */
export function gridOf(
  places: PagePlaces,
  w: PlaceWidget,
  own: Found | null = null,
  item: Found | null = null,
  option: Found | null = null,
): Found | null {
  const r = w.rect;
  const aligned = (o: PlaceWidget): boolean =>
    Math.abs(o.rect.x0 - r.x0) <= ALIGNED && Math.abs(o.rect.x1 - r.x1) <= ALIGNED;
  const col = contiguous(places, places.widgets.filter(aligned), w);
  const top = col[0];
  if (top === undefined || ownAbove(places, col, w)) return null;
  if (col.length < 3 && (col.length < 2 || !headCell(places, top))) return null;
  const row = rowBoxes(places, w);
  if (own !== null && !opensRow(places, w, row)) return null;
  const { header, rowsBefore } = headerOf(places, top);
  if (header === null || header.text === own?.text) return null;
  const rowText = own ?? rowTextOf(places, w, row, item);
  const closest = header.pieces.at(-1);
  if (closest === undefined) return null;
  const ordinal = rowOf(places, col, w) + rowsBefore;
  const column = columnLabel(places, header, r, option);
  return {
    ...found(
      "grid",
      [...(rowText?.pieces ?? []), ...header.pieces, ...(option?.pieces ?? [])],
      closest,
      header.distance,
      HEADER_LINES * LINE * header.size,
    ),
    text: `${rowText?.text ?? `row ${ordinal}`} · ${column}`,
  };
}

/** A ruled cell with words set right on a column's top box, aligned on both its edges: the column's own heading. */
const headCell = (places: PagePlaces, top: PlaceWidget): boolean =>
  places.boxes.some(
    (b) =>
      Math.abs(b.x0 - top.rect.x0) <= ALIGNED &&
      Math.abs(b.x1 - top.rect.x1) <= ALIGNED &&
      Math.abs(b.bottom - top.rect.top) <= ALIGNED &&
      places.pieces.some((p) => inside(p.rect, b) && letters(p.text) >= 2),
  );

/**
 * `w`'s row in its table, from 1: its place in its column's run, unless another column of the table spans the same rows
 * with fewer boxes, as when each row stacks two boxes (a start and an end date); then the row of that column's box
 * beside `w`.
 */
function rowOf(places: PagePlaces, col: readonly PlaceWidget[], w: PlaceWidget): number {
  const first = col[0];
  const last = col.at(-1);
  if (first === undefined || last === undefined) return col.indexOf(w) + 1;
  const tall = height(first.rect);
  const beside = places.widgets.filter(
    (o) =>
      !col.includes(o) &&
      !overlapsX(o.rect, w.rect) &&
      o.rect.top >= first.rect.top - tall &&
      o.rect.bottom <= last.rect.bottom + tall,
  );
  const columns = new Map<string, PlaceWidget[]>();
  for (const o of beside) {
    const key = `${Math.round(o.rect.x0 / ALIGNED)}:${Math.round(o.rect.x1 / ALIGNED)}`;
    columns.set(key, [...(columns.get(key) ?? []), o]);
  }
  const spans = (c: readonly PlaceWidget[]): boolean =>
    c.length >= 3 &&
    c.length < col.length &&
    Math.abs((c[0]?.rect.top ?? 0) - first.rect.top) <= tall &&
    Math.abs((c.at(-1)?.rect.bottom ?? 0) - last.rect.bottom) <= tall;
  const rows = [...columns.values()]
    .map((c) => [...c].sort((a, b) => a.rect.top - b.rect.top))
    .filter(spans)
    .sort((a, b) => a.length - b.length)[0];
  if (rows === undefined) return col.indexOf(w) + 1;
  // The box beside it that it shares the most height with, else the one whose middle is nearest its own.
  const middle = (r: Rect): number => (r.top + r.bottom) / 2;
  const shared = (o: PlaceWidget): number =>
    Math.min(o.rect.bottom, w.rect.bottom) - Math.max(o.rect.top, w.rect.top);
  const ranked = rows
    .map((o, i) => ({ i, shared: shared(o), off: Math.abs(middle(o.rect) - middle(w.rect)) }))
    .sort((a, b) => b.shared - a.shared || a.off - b.off);
  return (ranked[0]?.i ?? col.indexOf(w)) + 1;
}

/** Whether `w`'s own words open its row: a row of two boxes or more whose other boxes have no words of their own. */
function opensRow(places: PagePlaces, w: PlaceWidget, row: readonly PlaceWidget[]): boolean {
  const labelled = (o: PlaceWidget): boolean => {
    const words = o === w ? null : places.left(o);
    return words !== null && letters(words.text) >= 2;
  };
  return row.length >= 2 && !row.some(labelled);
}

/** A row's boxes: a box split in parts counts once, but table cells set edge to edge each have a header. */
function rowBoxes(places: PagePlaces, w: PlaceWidget): PlaceWidget[] {
  const r = w.rect;
  const headed = (o: PlaceWidget): boolean => {
    const head = places.group(o)[0] ?? o;
    return head === o || headPiece(places, o) !== headPiece(places, head);
  };
  return places.widgets.filter(
    (o) => onBand(o.rect, r) && Math.abs(height(o.rect) - height(r)) <= ALIGNED && headed(o),
  );
}

/** A column's part of a grid label: its name, or for an option, the column's item and the option ("(d) No"). */
function columnLabel(places: PagePlaces, header: Found, r: Rect, option: Found | null): string {
  const name = columnName(places, header, r);
  if (option === null) return name;
  const opens = headItem(places, header, r);
  return opens === null ? `${name}: ${option.text}` : `${opens} ${option.text}`;
}

/** The nearest words over a box within HEADER_LINES line heights: its column header's last line. */
const headPiece = (places: PagePlaces, o: PlaceWidget): Piece | undefined =>
  places.above(o.rect, HEADER_LINES)?.pieces.at(-1);

/**
 * The item that opens a column's header ("(d)" of "(d) Was the care provider your household employee?"), from its
 * lines up through the lines over the column, for a column of options that answer its question in every row.
 */
function headItem(places: PagePlaces, header: Found, r: Rect): string | null {
  let at = header.pieces[0];
  for (let k = 0; k < WRAP_LINES && at !== undefined; k++) {
    const opens = ITEM.exec(at.text)?.[0];
    if (opens !== undefined) return opens.trim();
    const a = at;
    at = places.pieces
      .filter(
        (p) =>
          overlapsX(p.rect, r) &&
          p.rect.bottom <= a.rect.top + 1 &&
          a.rect.top - p.rect.bottom <= LINE * a.size,
      )
      .sort((x, y) => y.rect.bottom - x.rect.bottom)[0];
  }
  return null;
}

/**
 * A column's name: its header less an instruction after a dash ("Designation— Insert above letter (a–r)."), under
 * the header that spans it and its neighbour.
 */
function columnName(places: PagePlaces, header: Found, r: Rect): string {
  const cut = header.text.replace(/\s*—\s*\p{Lu}.*$/u, "") || header.text;
  const head = header.pieces[0];
  const span = header.pieces.length === 1 && head !== undefined ? spanOf(places, head, r) : null;
  return span === null ? cut : `${span.text}: ${cut}`;
}

/**
 * A column's header: the words over its run's first box. A table's first row may start after its line's words
 * ("5 List name of payer: [    ]"): a box right over the run's first, ending where the column ends, is the table's
 * first row, counted before the run, and its words head the column.
 */
function headerOf(
  places: PagePlaces,
  top: PlaceWidget,
): { readonly header: Found | null; readonly rowsBefore: number } {
  const r = top.rect;
  const opener = places.widgets.find(
    (o) =>
      Math.abs(o.rect.x1 - r.x1) <= ALIGNED &&
      o.rect.x0 > r.x0 + ALIGNED &&
      Math.abs(height(o.rect) - height(r)) <= ALIGNED &&
      r.top - o.rect.bottom >= -1 &&
      r.top - o.rect.bottom <= 0.5 * height(r),
  );
  if (opener === undefined) return { header: places.aboveOf(top, HEADER_LINES), rowsBefore: 0 };
  const opens = places.left(opener);
  const named = opens !== null && letters(opens.text) >= 2;
  return { header: named ? opens : places.aboveOf(top, HEADER_LINES), rowsBefore: 1 };
}

/** A row's item before `w` ("iii"), else its words before its first box that takes text, when `w` is not that box. */
function rowTextOf(
  places: PagePlaces,
  w: PlaceWidget,
  row: readonly PlaceWidget[],
  item: Found | null,
): Found | null {
  if (item !== null && ITEM_ONLY.test(item.text.trim())) return item;
  const first = row.filter((o) => !o.button).sort((a, b) => a.rect.x0 - b.rect.x0)[0];
  return first === undefined || first === w ? null : places.left(first);
}

/**
 * The header over a short column header that spans it and its neighbour: "(a) Qualifying person's name" over "First"
 * and "Last". `head`: the column header's piece; `r`: the column's box.
 */
function spanOf(places: PagePlaces, head: Piece, r: Rect): Piece | null {
  if (head.text.split(" ").length > 2) return null;
  return (
    places.pieces.find(
      (p) =>
        p.rect.bottom <= head.rect.top + 1 &&
        head.rect.top - p.rect.bottom <= 1.5 * head.size &&
        Math.min(p.rect.x1, r.x1) - Math.max(p.rect.x0, r.x0) > 1 &&
        (p.rect.x0 < r.x0 || p.rect.x1 > r.x1) &&
        p.rect.x1 - p.rect.x0 <= 2 * (r.x1 - r.x0) &&
        letters(p.text) >= 2,
    ) ?? null
  );
}

/** The smallest ruled box that holds the widget and is not much larger, and the free text inside it. */
export function cellOf(places: PagePlaces, w: PlaceWidget): Found | null {
  const r = w.rect;
  const area = (b: Rect): number => (b.x1 - b.x0) * (b.bottom - b.top);
  const holds = (b: Rect): boolean =>
    b.x0 <= r.x0 + 1 && b.x1 >= r.x1 - 1 && b.top <= r.top + 1 && b.bottom >= r.bottom - 1;
  const holder = places.boxes
    .filter((b) => holds(b) && area(b) <= 6 * area(r) && area(b) > area(r) * 1.05)
    .sort((a, b) => area(a) - area(b))[0];
  const within =
    holder === undefined
      ? []
      : places.pieces.filter((p) => !places.taken.has(p) && inside(p.rect, holder));
  const first = within[0];
  return first === undefined ? null : found("cell", within, first, 0, 1);
}
