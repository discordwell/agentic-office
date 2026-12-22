// The look a new table row takes. In a column whose cells' colours go with their words (states.ts), a new cell takes
// the look of a cell of the table holding its word, one this save deletes too, else the fill and words' colour of one
// in another table, or with none the plain look, no fill of its own, which the table's style fills. Where each row's
// cells share one fill, the whole row follows such a column: the one with the fewest words, the last of equals. Any
// other cell copies the cell of the row it is put beside. The receipt says what fill each new cell of a column whose
// fills differ took, and how to fill one that took none. A row whose line copies another's with its anchors looks as
// that row, and one moved here from another table keeps its cells' looks, but for a cell of other words than its own
// there, which takes its word's colours; where no cell holds its word, a copied row's keeps those it copies. A fill or
// words' colour the table's line gives the new row is each cell's but one that takes its word's.
import type { PieceNode, RowNode } from "@agentic-office/service/ao/deck";
import { wordOf } from "@agentic-office/contracts/states";
import { q } from "./change.ts";
import type { Asked } from "./diff-cells.ts";
import {
  bodyOf,
  columnOf,
  hasHeader,
  names,
  rowWide,
  statesOf,
  varied,
  type Cell,
  type CodedColumn,
  type Sides,
  type Tint,
} from "./states.ts";

export interface RowLook {
  /** Per new cell, the base cell whose look it takes, or null for the plain look; absent: each the cell beside's. */
  readonly like?: readonly (string | null)[];
  /** Per new cell, the cell of another table whose fill and words' colour it takes, or null; absent: none does. */
  readonly colorsLike?: readonly (string | null)[];
  /** Per new cell, the fill the table's line gives it, `none` for no fill, or null for its look's; absent: it gives none. */
  readonly fills?: readonly (string | null)[];
  /** Per new cell, its words' colour as the table's line gives it, or null for its look's; absent: it gives none. */
  readonly colors?: readonly (string | null)[];
  /** What the receipt adds to the row's line: the fills it took, or "". */
  readonly said: string;
  /** The line that fills the cells left with no fill of their own, or "". */
  readonly then: string;
}

/** A tint in the receipt's words. */
export function tintSaid({ fill, ink }: Tint): string {
  const words = ink === null ? "" : `words ${ink}`;
  if (fill === null || fill === "none") return `with no fill of its own${words === "" ? "" : `, ${words}`}`;
  return `filled ${fill}${words === "" ? "" : `, ${words}`}`;
}

/** The colours a table's line gives its new cells, as an op that adds them takes them. */
export function inOp(named: readonly Asked[]): Pick<RowLook, "fills" | "colors"> {
  const [fills, colors] = [named.map((x) => x.fill ?? null), named.map((x) => x.color ?? null)];
  return { ...(fills.some((x) => x !== null) ? { fills } : {}), ...(colors.some((x) => x !== null) ? { colors } : {}) };
}

/** What the table's line gives a new row, in the receipt's words, by the first cell it names; "" where it names none. */
function namedSaid(named: readonly Asked[]): string {
  const x = named.find((y) => y.fill !== undefined || y.color !== undefined);
  if (x?.fill !== undefined) return tintSaid({ fill: x.fill, ink: x.color ?? null });
  return x?.color === undefined ? "" : `words ${x.color}`;
}

/** A new row's look with what the table's line gives its cells over it, `by` between the two in the receipt's words. */
function withNamed(look: RowLook, named: readonly Asked[], by: "; " | ", else "): RowLook {
  const own = namedSaid(named);
  return { ...look, ...inOp(named), said: own === "" || look.said === "" ? own + look.said : `${own}${by}${look.said}` };
}

/** Where the cell whose colours another takes stands, in the receipt's words. */
export function whereSaid(x: Cell): string {
  if (x.of !== null) return `as in the row of ${q(x.row)} in table {${x.of.table}} of ${x.of.file}`;
  return x.was ? `as the row of ${q(x.row)} had it before this save` : `as in the row of ${q(x.row)}`;
}

interface Looks {
  readonly like: (string | null)[];
  readonly colorsLike: (string | null)[];
  readonly said: string[];
  /** The new cells left plain, as no cell holds their word. */
  readonly plain: string[];
  /** What the table's line gives each, less what it takes of its word. */
  readonly named: Asked[];
}

/** The table a new row joins, the body cells its colours are read from, and the deck's other coded columns. */
export interface Table {
  readonly piece: PieceNode;
  readonly body: readonly (readonly Cell[])[];
  readonly others: readonly CodedColumn[];
}

/** The row a new row looks like where no word of its own says otherwise, and how the receipt names it. */
interface Pattern {
  readonly row: RowNode;
  /** `the row it is put after`, `the row it copies`. */
  readonly named: string;
  /** The new row was copied from it, so a word no other row holds keeps its look. */
  readonly copied: boolean;
}

/** The cell whose word a new cell of column `c` holds: the one it was copied from where that holds it, else the first. */
function holding(states: readonly Cell[], text: string, from: Pattern, c: number): Cell | undefined {
  const own = from.copied ? states.find((x) => x.anchor === from.row.cells[c]?.anchor) : undefined;
  return own?.word === wordOf(text) ? own : states.find((x) => x.word === wordOf(text));
}

/** The colours of a column's cell `anchor` names. */
const tintAt = (t: Table, c: number, anchor: string | null): Tint =>
  t.body.flatMap((r) => r[c] ?? []).find((x) => x.anchor === anchor)?.tint ?? { fill: null, ink: null };

/** Each new cell's look, by its column, and what the receipt says of it. */
function byColumn(t: Table, from: Pattern, cells: readonly string[], named: readonly Asked[]): Looks {
  const out: Looks = { like: [], colorsLike: [], said: [], plain: [], named: [] };
  cells.forEach((text, c) => {
    const near = from.row.cells[c]?.anchor ?? null;
    const states = statesOf(t.piece, t.body, c, t.others);
    const hit = states === null ? undefined : holding(states, text, from, c);
    const asNear = states === null || (hit === undefined && from.copied);
    const other = hit !== undefined && hit.of !== null;
    out.like.push(asNear || other ? near : (hit?.anchor ?? null));
    out.colorsLike.push(other ? hit.anchor : null);
    out.named.push(besides(named[c], hit?.tint));
    const filled = named[c]?.fill !== undefined;
    if (asNear) {
      if (!filled && (states !== null || varied(columnOf(t.body, c))))
        out.said.push(`${q(text)} ${tintSaid(tintAt(t, c, near))}, as ${from.named}`);
    } else if (hit !== undefined) out.said.push(`${q(text)} ${tintSaid(hit.tint)}, ${whereSaid(hit)}`);
    else if (wordOf(text) !== "" && !filled) {
      out.said.push(`${q(text)} with no fill of its own, the plain look: no row of this table holds it`);
      out.plain.push(text);
    }
  });
  return out;
}

/** What the table's line gives a new cell, less a colour it takes of its word, `tint`. */
const besides = (named: Asked | undefined, tint: Tint | undefined): Asked => ({
  ...(named?.fill === undefined || (tint?.fill ?? null) !== null ? {} : { fill: named.fill }),
  ...(named?.color === undefined || (tint?.ink ?? null) !== null ? {} : { color: named.color }),
});

/**
 * The whole row's look, after the row whose key column `k` holds its word, else the row it copies or the plain look. A
 * fill the table's line gives the row is its own, on the words of the row beside where no row holds its word.
 */
function byRow(t: Table, k: number, states: readonly Cell[], from: Pattern, cells: readonly string[], named: readonly Asked[]): Looks {
  const looks = byKey(t, k, states, from, cells);
  if (!named.some((x) => x.fill !== undefined)) return { ...looks, named: [...named] };
  const like = looks.plain.length > 0 ? from.row.cells.map((x) => x.anchor) : looks.like;
  return { like, colorsLike: looks.colorsLike, said: [], plain: [], named: [...named] };
}

function byKey(t: Table, k: number, states: readonly Cell[], from: Pattern, cells: readonly string[]): Omit<Looks, "named"> {
  const word = cells[k] ?? "";
  const named = hasHeader(t.piece) ? q(t.piece.rows[0]?.cells[k]?.text ?? "") : `column ${k + 1}`;
  const hit = holding(states, word, from, k);
  const none = cells.map(() => null);
  const own = from.row.cells.map((x) => x.anchor);
  if (hit === undefined && from.copied) {
    const said = [`${tintSaid(tintAt(t, k, own[k] ?? null))}, as ${from.named}`];
    return { like: own, colorsLike: none, said, plain: [] };
  }
  if (hit === undefined)
    return {
      like: none,
      colorsLike: none,
      said: [`with no fill of its own, the plain look: no row's ${named} is ${q(word)}`],
      plain: [word],
    };
  if (hit.of !== null)
    return {
      like: own,
      colorsLike: cells.map(() => hit.anchor),
      said: [`${tintSaid(hit.tint)}, ${whereSaid(hit)}`],
      plain: [],
    };
  const row = t.body.find((r) => r[k]?.anchor === hit.anchor) ?? [];
  const as = hit.was ? `${whereSaid(hit)}, its ${named} ${q(word)} too` : `as the row of ${q(hit.row)}, whose ${named} is ${q(word)} too`;
  return {
    like: cells.map((_, c) => row[c]?.anchor ?? null),
    colorsLike: none,
    said: [`${tintSaid(hit.tint)}, ${as}`],
    plain: [],
  };
}

/** The column whose words the fills of rows each one colour follow: of those whose colours go with their words, the fewest, the last of equals. */
export function keyColumn(t: Table, width: number): { readonly k: number; readonly states: readonly Cell[] } | null {
  let best: { readonly k: number; readonly states: readonly Cell[]; readonly n: number } | null = null;
  for (let k = 0; k < width; k++) {
    const states = statesOf(t.piece, t.body, k, t.others);
    const n = new Set(columnOf(t.body, k).map((x) => x.word)).size;
    if (states !== null && (best === null || n <= best.n)) best = { k, states, n };
  }
  return best;
}

/** What a receipt says to write for the new cells left plain. */
const thenFor = (plain: readonly string[]): string =>
  plain.length === 0
    ? ""
    : `to fill ${plain.map(q).join(" and ")}, write \`cell fills {anchor} RRGGBB\` on the table's line, the anchor as the new row's line now has it`;

/**
 * The row a new row put `where` beside `near` looks like by default, as deck.table's add_row takes it: `near`, but under
 * the header row the first body row, one that stays (`stay`) where any does.
 */
function lookRow(base: PieceNode, near: RowNode, where: string, stay: ReadonlySet<string>): RowNode {
  const head = base.rows[0]?.cells[0]?.anchor;
  if (where !== "after" || !hasHeader(base) || near.cells[0]?.anchor !== head) return near;
  const body = base.rows.slice(1);
  return body.find((r) => r.cells.some((x) => x.anchor !== null && stay.has(x.anchor))) ?? body[0] ?? near;
}

/** A cell a new row's cell was moved or copied from: its anchor, or null for one typed with none, and its words there. */
export interface Own {
  readonly anchor: string | null;
  readonly text: string;
}

/**
 * Where a new row goes: `where` ("after" or "before") the row it is put beside; the rows with a cell in `stay` stay.
 * `copies`: the cells its line was copied from with their anchors.
 */
interface Place {
  readonly where: string;
  readonly stay: ReadonlySet<string>;
  readonly copies?: readonly Own[] | undefined;
  /** What the table's line gives each new cell. */
  readonly named: readonly Asked[];
  /** Where the table's rows are filled by turns, the row whose turn a new row after the last takes. */
  readonly turn?: readonly Cell[] | undefined;
  /** The columns of the deck's tables whose colours go with their words. */
  readonly others: readonly CodedColumn[];
}

/** The looks of a new row of `cells`, or null where the table's line does not say its cells' colours. */
function looksOf(sides: Sides, from: Pattern, cells: readonly string[], at: Place): Looks | null {
  const body = bodyOf(sides);
  if (body === null || body[0]?.length !== cells.length) return null;
  const t = { piece: sides.piece, body, others: at.others };
  const key = rowWide(body) ? keyColumn(t, cells.length) : null;
  return key === null ? byColumn(t, from, cells, at.named) : byRow(t, key.k, key.states, from, cells, at.named);
}

/** The look of a row moved here from another table: each cell as it looked there (cellsElsewhere). */
export function movedLook(sides: Sides, near: RowNode, cells: readonly string[], own: readonly Own[], at: Place): RowLook {
  const beside = lookRow(sides.piece, near, at.where, at.stay);
  const typed = own.some((x) => x.anchor === null) ? `; its cells with no anchor as the row it is put ${at.where}` : "";
  return cellsElsewhere(sides, beside, cells, own, at, { as: `each cell as it looked there${typed}`, copied: false });
}

/**
 * The look of a row whose cells are `own` of another table: each cell's own there, a cell typed with no anchor that of
 * the cell beside, and one of other words than there the colours of its word, where the column's go with theirs: a word
 * no cell holds leaves a copied row's cell (`by.copied`) as the one it copies, any other plain. `by.as`: how the receipt
 * says the cells look.
 */
function cellsElsewhere(
  sides: Sides,
  beside: RowNode,
  cells: readonly string[],
  own: readonly Own[],
  at: Place,
  by: { readonly as: string; readonly copied: boolean },
): RowLook {
  const body = bodyOf(sides);
  const like = own.map((x, c) => x.anchor ?? beside.cells[c]?.anchor ?? null);
  const colorsLike: (string | null)[] = own.map(() => null);
  const named = [...at.named];
  const [said, plain]: [string[], string[]] = [[], []];
  cells.forEach((text, c) => {
    const was = own[c];
    if (was === undefined || was.anchor === null || wordOf(was.text) === wordOf(text)) return;
    if (body === null || names(sides.now, was.anchor)) return;
    const states = statesOf(sides.piece, body, c, at.others);
    if (states === null) return;
    const hit = states.find((x) => x.word === wordOf(text));
    if (hit === undefined && (by.copied || named[c]?.fill !== undefined)) return;
    named[c] = besides(named[c], hit?.tint);
    if (hit === undefined) {
      like[c] = null;
      plain.push(text);
    } else colorsLike[c] = hit.anchor;
    said.push(`${q(text)} ${hit === undefined ? "with no fill of its own" : `${tintSaid(hit.tint)}, ${whereSaid(hit)}`}`);
  });
  const but = said.length === 0 ? "" : `, but ${said.join("; ")}`;
  const colours = colorsLike.some((a) => a !== null) ? { colorsLike } : {};
  return withNamed({ like, ...colours, said: `${by.as}${but}`, then: thenFor(plain) }, named, ", else ");
}

/** The look of a new row of `cells` put `where` ("after" or "before") the row `near` of the table `sides` holds. */
export function rowLook(sides: Sides, near: RowNode, cells: readonly string[], at: Place): RowLook {
  const beside = lookRow(sides.piece, near, at.where, at.stay);
  const copies = at.copies;
  if (copies === undefined && at.turn !== undefined) {
    const said = at.named.some((x) => x.fill !== undefined) ? "" : `${tintSaid(at.turn[0]?.tint ?? { fill: null, ink: null })}, the next of the two fills its rows take by turns`;
    return withNamed({ like: at.turn.map((x) => x.anchor), said, then: "" }, at.named, "; ");
  }
  const home = sides.piece.rows.find((r) => r.cells.some((x) => x.anchor !== null && copies?.some((y) => y.anchor === x.anchor)));
  if (copies !== undefined && home === undefined)
    return cellsElsewhere(sides, beside, cells, copies, at, { as: "each cell as the one its line copies", copied: true });
  const from: Pattern =
    copies === undefined
      ? { row: beside, named: `the row it is put ${at.where}`, copied: false }
      : {
          row: { ...beside, cells: copies.map((x, c) => ({ anchor: x.anchor ?? beside.cells[c]?.anchor ?? null, text: "" })) },
          named: `the row of ${q(home?.cells[0]?.text ?? "")}, which its line copies`,
          copied: true,
        };
  const looks = looksOf(sides, from, cells, at);
  if (from.copied && (looks === null || looks.said.length === 0))
    return withNamed({ like: from.row.cells.map((x) => x.anchor), said: `in the look of ${from.named}`, then: "" }, looks?.named ?? at.named, ", else ");
  if (looks === null) return withNamed({ said: "", then: "" }, at.named, "; ");
  const [said, then] = [looks.said.join("; "), thenFor(looks.plain)];
  const colorsLike = looks.colorsLike.some((a) => a !== null) ? { colorsLike: looks.colorsLike } : {};
  const same = looks.like.every((a, c) => a !== null && a === near.cells[c]?.anchor);
  return withNamed({ ...(same ? {} : { like: looks.like }), ...colorsLike, said, then }, looks.named, "; ");
}
