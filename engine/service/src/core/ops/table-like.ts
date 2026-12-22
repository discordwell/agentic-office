// A new table made like another, whole: that table's properties (its lines, its cells' margins), its grid widths, by
// content when its column count differs, fitted to the text width, its cells' look and their paragraphs' space, its
// first row's look and its rows' heights. The other table is one of the document, or, in a file made like another that
// has no table yet, the one that file's tables look like most (DocPolicy.ownTable, starters/like-table.ts).
import type { AnchorId, NewBlock, RowHeight } from "@agentic-office/types";
import { wAt } from "../revisions/write/xml.ts";
import type { CellLook } from "../revisions/write/index.ts";
import {
  bordersText,
  readBorders,
  SIDES,
  styleBorders,
  type Edge,
  type Side,
  type StyleSheet,
} from "../styles/index.ts";
import { cellFill } from "../styles/para.ts";
import { blockReader, readBlocks } from "../wml/blocks.ts";
import { FieldReader } from "../wml/fields.ts";
import {
  child,
  children,
  gridWidths,
  nameElements,
  type Named,
  type WRow,
  type WTable,
} from "../wml/index.ts";
import { tokenizeXml } from "../xml/index.ts";
import { cellLookOf, contentWeights, fitted, modelText, overBy, wordFloors } from "./table-fit.ts";
import { CELL_ROOM } from "./table-finish.ts";
import { finishCells, wordsOf } from "./table-follow.ts";
import { formWidths, noHead } from "./table-form.ts";
import { faced } from "./table-lined.ts";
import { pendingIn, spanOf } from "./table-guard.ts";
import { tableGutter } from "./table-gutter.ts";
import {
  autoWidth,
  fixedLayout,
  issue,
  lookNote,
  noFirstRow,
  source,
  type NewLook,
} from "./table-look-parts.ts";
import { fillsText, type TableContext } from "./table-page.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";

/** The table a new one is made like: the part it stands in, and whose it is, the document's or the like file's. */
interface Model {
  readonly n: Named;
  readonly table: WTable;
  readonly whose: "table" | "file";
}
type Asked = Pick<NewBlock, "widths" | "replaces" | "lined">;

/** A model table's properties a new table does not copy: its change record, its place and its indent. */
const OWN_PLACE = new Set(["w:tblPrChange", "w:tblpPr", "w:tblOverlap", "w:tblInd"]);
/** Its title and description, words on what it holds, which a table that replaces it keeps and another does not take. */
const OWN_WORDS = new Set(["w:tblCaption", "w:tblDescription"]);
/** The tblPr children that follow w:tblLayout (ECMA-376 Part 1 17.4.60's order). */
const AFTER_LAYOUT = new Set(["w:tblCellMar", "w:tblLook", ...OWN_WORDS]);

/**
 * The properties a new table takes from the model table `tblPr` (-1: none): all but its place, indent and width, which
 * can carry it past the margins (335 twips), and but its own words unless `replaces`; fixed when `fixed`.
 */
function likeProps(n: Named, tblPr: number, fixed: boolean, replaces: boolean): string {
  if (tblPr < 0) return "";
  const w = wAt(n.t, tblPr);
  const kids = children(n, tblPr).filter((x) => {
    const name = n.name[x] ?? "";
    return !OWN_PLACE.has(name) && (replaces || !OWN_WORDS.has(name));
  });
  const laid = !fixed || kids.some((x) => n.name[x] === "w:tblLayout");
  const out: string[] = [];
  for (const x of kids) {
    const name = n.name[x] ?? "";
    if (!laid && AFTER_LAYOUT.has(name) && !out.includes(fixedLayout(w))) out.push(fixedLayout(w));
    if (name === "w:tblLayout" && fixed) out.push(fixedLayout(w));
    else out.push(name === "w:tblW" ? autoWidth(w) : source(n, x));
  }
  if (!laid && !out.includes(fixedLayout(w))) out.push(fixedLayout(w));
  return out.join("");
}

/**
 * The lines a table shows, in words: on each side the line all its cells there draw of their own, which Word draws over
 * the table's, else the table's own over its style's. Cells of a side that draw it differently are said as such.
 */
export function linesShown(sheet: StyleSheet, n: Named, table: WTable): string {
  const own = readBorders(n, child(n, child(n, table.at, "w:tblPr"), "w:tblBorders"));
  const cells = table.rows.map((r) =>
    r.cells.map((c) => readBorders(n, child(n, child(n, c.at, "w:tcPr"), "w:tcBorders"))),
  );
  const onSide: Readonly<Record<Side, readonly (Edge | undefined)[]>> = {
    top: (cells[0] ?? []).map((c) => c.top),
    bottom: (cells.at(-1) ?? []).map((c) => c.bottom),
    left: cells.map((r) => r[0]?.left),
    right: cells.map((r) => r.at(-1)?.right),
    insideH: cells.slice(0, -1).flatMap((r) => r.map((c) => c.bottom)),
    insideV: cells.flatMap((r) => r.slice(0, -1).map((c) => c.right)),
  };
  const shown: Partial<Record<Side, Edge>> = { ...styleBorders(sheet, table.styleId), ...own };
  for (const side of SIDES) {
    const [first, ...others] = onSide[side];
    if (others.some((e) => JSON.stringify(e) !== JSON.stringify(first)))
      return "the lines its cells draw";
    if (first !== undefined) shown[side] = first;
  }
  return bordersText(shown);
}

/** Whether every cell of row `r` that has words has them all bold. */
const bold = (r: WRow | undefined): boolean => {
  const texts = (r?.cells ?? []).flatMap((c) =>
    c.blocks.flatMap((b) =>
      b.k === "p" ? b.pieces.flatMap((x) => (x.k === "text" && x.text.trim() !== "" ? [x] : [])) : [],
    ),
  );
  return texts.length > 0 && texts.every((x) => x.props.b === true);
};

/** Whether the table's first row is its head: one that repeats, or one set apart from the row under it, filled or bold. */
export function headed(n: Named, table: WTable): boolean {
  const [first, second] = table.rows;
  if (first === undefined || first.header || second === undefined) return first?.header === true;
  const filled = (r: WRow): boolean => r.cells.length > 0 && r.cells.every((c) => cellFill(n, c.at) !== "none");
  return (filled(first) && !filled(second)) || (bold(first) && !bold(second));
}

/**
 * Each row's height in a new table of `count` rows like `table`: its first row's for a header row, and for the others
 * the one all its other rows share. At least so high: words longer than the model's are never cut off.
 */
function rowHeights(table: WTable, count: number, header: boolean): (RowHeight | null)[] | undefined {
  const rest = table.rows.slice(header ? 1 : 0).map((r) => r.height);
  const same = (h: RowHeight | null | undefined): boolean =>
    h?.points === rest[0]?.points && h?.rule === rest[0]?.rule;
  const least = (h: RowHeight | null | undefined): RowHeight | null =>
    h === null || h === undefined ? null : { points: h.points, rule: "atLeast" };
  const body = rest.every(same) ? least(rest[0]) : null;
  const first = header ? least(table.rows[0]?.height) : body;
  if (first === null && body === null) return undefined;
  return Array.from({ length: count }, (_, k) => (k === 0 ? first : body));
}

/** The space the model's cell paragraphs set of their own, as its first body cell with words states it. */
function spaced(n: Named, table: WTable, cell: CellLook): CellLook {
  const p = modelText(table)?.para.at;
  const spacing = p === undefined ? -1 : child(n, child(n, p, "w:pPr"), "w:spacing");
  return spacing < 0 ? cell : { ...cell, para: { spacing: source(n, spacing), jc: "" } };
}

/** A new table like the model: its properties, its widths fitted to the text width, its cells' and rows' look. */
function modelLook(
  c: TableContext,
  t: Target,
  where: "before" | "after",
  { n, table, whose }: Model,
  rows: readonly (readonly string[])[],
  asked: Asked,
): NewLook {
  const { sheet } = c.wdoc;
  const replaces = asked.replaces === true;
  // A new table sits in the text, as wide as its grid: the model's width, indent and floating place, which can carry
  // it past the margins (335 twips), stay with the model.
  const widths = gridWidths(n, table.at);
  const text = c.text.width;
  const theirWidth = widths.reduce((a, b) => a + b, 0) || text;
  // One that fills the text of its own page is followed in that, on a wider page too.
  const fills = !replaces && fillsText(c, n, table.at, theirWidth);
  const total = fills ? text : Math.min(theirWidth, text);
  const theirs = cellLookOf(sheet, n, table, table.styleId);
  const fit = faced(wAt(n.t, table.at), sheet, theirs, asked.lined?.face, table.styleId);
  // Another column count shares the width by content.
  const same = widths.length === (rows[0]?.length ?? 0);
  // A form of labels and blanks shares it by its labels, but like another form.
  const none = replaces ? null : noHead(rows);
  const form = noHead(table.rows.map((r) => r.cells.map(wordsOf))) === none;
  const sides = Math.max(2 * CELL_ROOM.left, (tableGutter(n, table.at) ?? 0) * 20);
  const own = (same && form) || replaces ? null : formWidths(rows, fit, sides, total);
  const weights = asked.widths ?? own ?? (same ? widths : contentWeights(rows));
  const floors = wordFloors(rows, fit.points);
  const within = asked.widths === undefined ? total : text;
  const over = overBy(floors, within);
  const header = replaces ? table.rows[0]?.header === true : headed(n, table) && none === null;
  const finish = finishCells(rows, header, { n, table }, true);
  const heights = replaces ? undefined : rowHeights(table, rows.length, header);
  const props = likeProps(n, child(n, table.at, "w:tblPr"), over > 0, replaces);
  // The model's style may set its first row apart, which a form's first label is not.
  const plain = none !== null && asked.lined?.header !== true;
  return {
    look: {
      tblPr: plain ? noFirstRow(props) : props,
      widths: fitted(weights, floors, within),
      header,
      cell: replaces ? fit.cell : spaced(n, table, fit.cell),
      head: fit.head === null || replaces ? fit.head : { ...fit.head, cell: spaced(n, table, fit.head.cell) },
      cells: finish.cells,
      ...(heights === undefined ? {} : { heights }),
    },
    note: lookNote(sheet, t, where, table.styleId, linesShown(sheet, n, table), fit, table, over, {
      words: rows,
      shade: null,
      right: finish.right,
      header,
      ...(none === null ? {} : { noHead: none }),
      whose,
    }),
  };
}

/** A new table like the one `like` names. */
export function likeLook(
  c: TableContext,
  t: Target,
  n: Named,
  where: "before" | "after",
  like: AnchorId,
  path: string,
  rows: readonly (readonly string[])[],
  asked: Asked,
): Found<NewLook> {
  const part = t.story.story.part;
  const located = locateTarget(c, like);
  if (!located.ok) return located;
  const s = located.value.block.source;
  if (s.k !== "tbl" || located.value.story.story.part !== part)
    return refuse(issue(path, `{${like}} is not a table of this story`, "the anchor of a table"));
  const tbl = s.table.at;
  const parts = [child(n, tbl, "w:tblPr"), child(n, tbl, "w:tblGrid")];
  const stop = pendingIn(c, part, parts.filter((x) => x >= 0).map((x) => spanOf(n, x)), like);
  if (stop !== null) return refuse(stop);
  return found(modelLook(c, t, where, { n, table: s.table, whose: "table" }, rows, asked));
}

/** The table a file made like another keeps of that file (DocPolicy.ownTable), read; null for none. */
function ownTable(c: Context): Model | null {
  if (c.ownTable === undefined) return null;
  const read = tokenizeXml(c.ownTable);
  if (!read.ok) return null;
  const n = nameElements(read.tokens);
  const reader = blockReader(n, c.wdoc.sheet, new Map(), new FieldReader());
  const table = readBlocks(reader, child(n, n.t.root, "w:body")).find((b) => b.k === "tbl");
  return table === undefined ? null : { n, table, whose: "file" };
}

/**
 * A new table like those of the file the document was made like, where the document has no table yet and `style`, the
 * table style asked for (null: none), is theirs; null where there is none to follow.
 */
export function ownLook(
  c: TableContext,
  t: Target,
  where: "before" | "after",
  rows: readonly (readonly string[])[],
  style: string | null,
  asked: Asked,
): NewLook | null {
  const own = ownTable(c);
  if (own === null) return null;
  const theirs = own.table.styleId ?? c.wdoc.sheet.defaultTable;
  if (style !== null && style !== theirs) return null;
  return modelLook(c, t, where, own, rows, asked);
}
