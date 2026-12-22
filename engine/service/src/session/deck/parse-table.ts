// deck.table's input as deck ops: exactly one verb per op. A new table names a slide or an empty placeholder, with its
// rows, an optional box and widths in inches, a size in points and its alt text; a row or column is named by any cell
// of it, with that cell's text as expect. `table` names a table or a cell of it whose columns are sized: to their
// text, within a width or the content area's, or each to a width sent; or whose rows share a height, or whose cells'
// text takes a size.
import type { DeckFillTable, DeckTableInput, Length } from "@agentic-office/contracts";
import type { AnchorId, DeckOp, Emu, NewTable } from "@agentic-office/types";
import { anchorOf, issue, lengthAt, need, type ParseKit } from "./parse-kit.ts";

type Item = DeckTableInput["ops"][number];

const VERBS = [
  "add",
  "addRow",
  "addColumn",
  "deleteRow",
  "deleteColumn",
  "moveRow",
  "colorCell",
  "table",
] as const;

/** Rows of one width; a short row is refused rather than padded, so no cell lands in the wrong column. */
export function rowsOf(rows: readonly (readonly string[])[], path: string): void {
  const width = rows[0]?.length ?? 0;
  if (width === 0) throw issue(path, "no rows", "rows of cell text, the first the header");
  for (const [r, row] of rows.entries())
    if (row.length !== width)
      throw issue(
        `${path}[${r}]`,
        `${row.length} cells, where the first row has ${width}`,
        `${width} cells in every row, "" for an empty one`,
      );
}

/** A new table's columns' widths, one a column of `rows`; null for none sent. */
function widthsOf(
  k: ParseKit,
  widths: readonly Length[] | undefined,
  rows: readonly (readonly string[])[],
  path: string,
): Emu[] | null {
  const out = widths?.map((w, c) => lengthAt(k, w, `${path}[${c}]`));
  if (out !== undefined && out.length !== (rows[0]?.length ?? 0))
    throw issue(path, `${out.length} widths`, "one width per column");
  return out ?? null;
}

/** A fill entry's table, as add_slide takes it, with its widths and size as add_table takes them. */
export function fillTableOf(k: ParseKit, t: DeckFillTable, path: string): NewTable {
  rowsOf(t.table, `${path}.table`);
  return {
    rows: t.table,
    header: t.header ?? true,
    widths: widthsOf(k, t.widths, t.table, `${path}.widths`),
    sizePt: t.size === undefined ? null : pointsOf(t.size, `${path}.size`),
    alt: t.alt ?? null,
  };
}

function addOp(k: ParseKit, o: Item, i: number): DeckOp {
  const rows = need(o.rows, `ops[${i}].rows`, 'rows of cell text: [["Option","Cost"],["A","£3"]]');
  rowsOf(rows, `ops[${i}].rows`);
  const at = o.at;
  const widths = widthsOf(k, o.widths, rows, `ops[${i}].widths`);
  if (o.size !== undefined) pointsOf(o.size, `ops[${i}].size`);
  return {
    op: "add_table",
    anchor: anchorOf(k, o.add ?? ""),
    rows,
    header: o.header ?? true,
    box:
      at === undefined
        ? null
        : {
            x: lengthAt(k, at.x, `ops[${i}].at.x`),
            y: lengthAt(k, at.y, `ops[${i}].at.y`),
            w: lengthAt(k, at.w, `ops[${i}].at.w`),
            h: lengthAt(k, at.h, `ops[${i}].at.h`),
          },
    widths,
    sizePt: o.size ?? null,
    alt: o.alt ?? null,
  };
}

const expectOf = (o: Item, i: number): string =>
  need(o.expect, `ops[${i}].expect`, 'the text of the cell you name, "" for an empty one');

function deleteOp(k: ParseKit, o: Item, i: number, verb: "deleteRow" | "deleteColumn"): DeckOp {
  return {
    op: "edit_table",
    anchor: anchorOf(k, o[verb] ?? ""),
    expect: expectOf(o, i),
    edit: verb === "deleteRow" ? "delete_row" : "delete_column",
  };
}

/** The cell an op's row or column goes beside: exactly one of after and before. */
function besideOf(o: Item, i: number): string {
  const beside = o.after ?? o.before;
  if (beside === undefined || (o.after !== undefined && o.before !== undefined))
    throw issue(
      `ops[${i}]`,
      "a new or moved row or column needs exactly one of after and before",
      '"after" or "before", a cell of the row or column beside it',
    );
  return beside;
}

function moveOp(k: ParseKit, o: Item, i: number): DeckOp {
  return {
    op: "edit_table",
    anchor: anchorOf(k, o.moveRow ?? ""),
    expect: expectOf(o, i),
    edit: "move_row",
    where: o.after === undefined ? "before" : "after",
    to: anchorOf(k, besideOf(o, i)),
  };
}

/** The cells a `like` or `colorsLike` names, one a cell of the op, or null for none sent. */
function likes(k: ParseKit, o: Item, i: number, key: "like" | "colorsLike", n: number): (AnchorId | null)[] | null {
  const sent = o[key];
  if (sent === undefined) return null;
  if (sent.length !== n) throw issue(`ops[${i}].${key}`, `${sent.length} looks`, `${n}, one per cell`);
  return sent.map((a) => (a === null ? null : anchorOf(k, a)));
}

function colorOp(k: ParseKit, o: Item, i: number): DeckOp {
  const like = likes(k, o, i, "like", 1);
  if (like === null)
    throw issue(`ops[${i}].like`, "no look", "[a cell whose fill and words' colour it takes], or [null] for none of its own");
  const cell = { anchor: anchorOf(k, o.colorCell ?? ""), expect: expectOf(o, i) };
  return { op: "edit_table", ...cell, edit: "color_cell", like: like[0] ?? null };
}

const COLOUR = /^(?:#?[0-9A-Fa-f]{6}|dk[12]|lt[12]|tx[12]|bg[12]|accent[1-6])$/u;

/** The colours `fills` or `colors` gives the new cells, one a cell of the op, or null for none sent. */
function coloursAt(o: Item, i: number, key: "fills" | "colors", n: number): (string | null)[] | null {
  const sent = o[key];
  if (sent === undefined) return null;
  if (sent.length !== n) throw issue(`ops[${i}].${key}`, `${sent.length} colours`, `${n}, one per cell`);
  const bad = sent.find((c) => c !== null && !COLOUR.test(c) && !(key === "fills" && c === "none"));
  if (bad != null) throw issue(`ops[${i}].${key}`, bad, "six hex digits, or a theme colour such as accent1");
  return sent.map((c) => c?.replace(/^#/u, "") ?? null);
}

function addLineOp(k: ParseKit, o: Item, i: number, verb: "addRow" | "addColumn"): DeckOp {
  const beside = besideOf(o, i);
  const cells = o[verb] ?? [];
  if (cells.length === 0) throw issue(`ops[${i}].${verb}`, "no cells", "the new cells' text");
  const like = likes(k, o, i, "like", cells.length);
  const colorsLike = likes(k, o, i, "colorsLike", cells.length);
  const [fills, colors] = [coloursAt(o, i, "fills", cells.length), coloursAt(o, i, "colors", cells.length)];
  return {
    op: "edit_table",
    anchor: anchorOf(k, beside),
    expect: expectOf(o, i),
    edit: verb === "addRow" ? "add_row" : "add_column",
    where: o.after === undefined ? "before" : "after",
    cells,
    ...(like === null ? {} : { like }),
    ...(colorsLike === null ? {} : { colorsLike }),
    ...(fills === null ? {} : { fills }),
    ...(colors === null ? {} : { colors }),
  };
}

/** A text size from 6 to 72 points, a new table's or a table's own. */
function pointsOf(size: number, path: string): number {
  if (size < 6 || size > 72) throw issue(path, `${size} pt`, "a text size from 6 to 72 points");
  return size;
}

/** The table a `table` op names, with its expect. */
const namedTable = (k: ParseKit, o: Item, i: number): { anchor: AnchorId; expect: string } => ({
  anchor: anchorOf(k, o.table ?? ""),
  expect: need(
    o.expect,
    `ops[${i}].expect`,
    "the table's label as a read shows it, or a cell's text",
  ),
});

/** A table's lines, from a quarter of a point to 6 points wide, alone in their op. */
function linesOp(k: ParseKit, o: Item, i: number): DeckOp {
  const path = `ops[${i}].lines`;
  const others = [o.widths, o.width, o.fit, o.height, o.size, o.header].some((x) => x !== undefined);
  if (others) throw issue(`ops[${i}]`, "lines with a size or header", '"lines" alone, or the others in an op of their own');
  const { lines } = o;
  if (typeof lines !== "object" || lines === null)
    return { op: "edit_table", ...namedTable(k, o, i), edit: "rule_cells", lines: lines ?? null };
  if (lines.pt < 0.25 || lines.pt > 6) throw issue(`${path}.pt`, `${lines.pt} pt`, "a width from 0.25 to 6 points");
  if (!COLOUR.test(lines.color))
    throw issue(`${path}.color`, lines.color, "six hex digits, or a theme colour such as accent1");
  const color = lines.color.replace(/^#/u, "");
  return {
    op: "edit_table",
    ...namedTable(k, o, i),
    edit: "rule_cells",
    lines: { pt: lines.pt, color, between: lines.between === "rows" },
  };
}

function sizeOp(k: ParseKit, o: Item, i: number): DeckOp {
  if (o.lines !== undefined) return linesOp(k, o, i);
  const sizes = o.widths !== undefined || o.width !== undefined || o.fit !== undefined;
  if (o.header !== undefined && sizes)
    throw issue(`ops[${i}]`, "header with a size", '"header" alone, or a size in an op of its own');
  if (o.size !== undefined && (sizes || o.header !== undefined || o.height !== undefined))
    throw issue(
      `ops[${i}]`,
      "size with widths, height, fit or header",
      '"size" alone, the text size of every cell, or the others in an op of their own',
    );
  if (o.size !== undefined)
    return {
      op: "edit_table",
      ...namedTable(k, o, i),
      edit: "size_text",
      sizePt: pointsOf(o.size, `ops[${i}].size`),
      ...(o.upTo === undefined ? {} : { upTo: typeof o.upTo === "number" ? pointsOf(o.upTo, `ops[${i}].upTo`) : o.upTo }),
    };
  if (o.height !== undefined && (sizes || o.header !== undefined))
    throw issue(
      `ops[${i}]`,
      "height with widths, fit or header",
      '"height" alone, the height the rows share, or the others in an op of their own',
    );
  if (o.height !== undefined)
    return {
      op: "edit_table",
      ...namedTable(k, o, i),
      edit: "size_rows",
      height: wide(k, o.height, `ops[${i}].height`),
    };
  if (o.header !== undefined)
    return { op: "edit_table", ...namedTable(k, o, i), edit: "mark_header", header: o.header };
  if (o.widths !== undefined && (o.width !== undefined || o.fit !== undefined))
    throw issue(
      `ops[${i}]`,
      "widths with width or fit",
      'widths alone, the table then as wide as their sum; or "fit":"content" with or without width',
    );
  if (o.widths === undefined && o.width === undefined && o.fit === undefined)
    throw issue(
      `ops[${i}]`,
      "nothing to change",
      '"fit":"content", "width":"content" or a width in inches, "widths", "height", "size", "lines" or "header"',
    );
  const width = o.width;
  return {
    op: "edit_table",
    ...namedTable(k, o, i),
    edit: "size_columns",
    width:
      width === undefined
        ? null
        : width === "content"
          ? "content"
          : wide(k, width, `ops[${i}].width`),
    widths: o.widths?.map((w, c) => wide(k, w, `ops[${i}].widths[${c}]`)) ?? null,
  };
}

/** A width or height in inches or with a unit, more than nothing. */
function wide(k: ParseKit, value: number | string, path: string): Emu {
  const emu = lengthAt(k, value, path);
  if (emu <= 0) throw issue(path, `${String(value)}`, "more than 0, in inches");
  return emu;
}

function tableOp(k: ParseKit, o: Item, i: number): DeckOp {
  const verbs = VERBS.filter((v) => o[v] !== undefined);
  const verb = verbs[0];
  if (verb === undefined || verbs.length > 1)
    throw issue(`ops[${i}]`, "an op is exactly one verb", VERBS.join(", "));
  if (o.alt !== undefined && verb !== "add")
    throw issue(
      `ops[${i}].alt`,
      "alt text beside an op that makes no table",
      "alt with add, or deck.picture's alt for a table there is",
    );
  const adds = verb === "addRow" || verb === "addColumn";
  if (o.like !== undefined && !adds && verb !== "colorCell")
    throw issue(`ops[${i}].like`, "looks beside an op that adds no row or column", "like with addRow or addColumn");
  if (o.colorsLike !== undefined && !adds)
    throw issue(`ops[${i}].colorsLike`, "colours beside an op that adds no row or column", "colorsLike with addRow or addColumn");
  for (const key of ["fills", "colors"] as const)
    if (o[key] !== undefined && !adds)
      throw issue(`ops[${i}].${key}`, "colours beside an op that adds no row or column", `${key} with addRow or addColumn`);
  if (o.lines !== undefined && verb !== "table")
    throw issue(`ops[${i}].lines`, "lines beside an op that names no table", "lines with table");
  if (o.upTo !== undefined && (verb !== "table" || o.size === undefined))
    throw issue(`ops[${i}].upTo`, String(o.upTo), 'with table and "size": "in proportion", or the largest size');
  if (verb === "table") return sizeOp(k, o, i);
  if (verb === "add") return addOp(k, o, i);
  if (verb === "deleteRow" || verb === "deleteColumn") return deleteOp(k, o, i, verb);
  if (verb === "moveRow") return moveOp(k, o, i);
  if (verb === "colorCell") return colorOp(k, o, i);
  return addLineOp(k, o, i, verb);
}

export const tableOps = (k: ParseKit, input: DeckTableInput): DeckOp[] =>
  input.ops.map((o, i) => tableOp(k, o, i));
