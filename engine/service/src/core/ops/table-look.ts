// What a new table looks like and where it may go. With `like`, it takes that table's properties, its grid widths
// (by content when its column count differs, fitted to the text width), its cells' look and whether its first row is
// a header row. Otherwise it fits the document (table-fit.ts): the style and borders of the document's tables, their
// cells' look, and widths across the text width from its content or as stated; with no table, a table style the
// file defines and no table uses. Its first row is a header row, since an accessibility check asks a new table for
// one. Its cells follow the table it follows, column by column (table-follow.ts); one with nothing to follow is
// finished as table-finish.ts says. A table that would touch another table or end its container gets a paragraph
// beside it (newTablePlace).
import type { RefusalReason, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, NewBlock } from "@agentic-office/types";
import type { Definition } from "../styles/define.ts";
import {
  bordersText,
  displayName,
  paragraphStyleName,
  readBorders,
  SIDES,
  styleBorders,
  type Borders,
  type StyleSheet,
} from "../styles/index.ts";
import type { TableLook } from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, gridWidths, type Named, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { elementRange, escapeAttribute } from "../xml/index.ts";
import {
  cellLookOf,
  contentWeights,
  documentTableStyle,
  fitted,
  isWordTable,
  modelTable,
  overBy,
  spareTableStyle,
  wordFloors,
  type FitLook,
} from "./table-fit.ts";
import { tableStyleOf } from "./table-format.ts";
import { cellRoom, headerShade, shadeMarkup } from "./table-finish.ts";
import { finishCells } from "./table-follow.ts";
import { pendingIn, spanOf } from "./table-guard.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { usualLook } from "./usual.ts";

/** US Letter less one-inch margins, in twentieths of a point: the text width when the section names none. */
const TEXT_WIDTH = 9360;
const BLOCKS = new Set(["w:p", "w:tbl", "w:sdt"]);

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The body's text width: its last section's page width less its left and right margins. */
function textWidth(c: Context): number {
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return TEXT_WIDTH;
  const sects = [...Array(n.t.count).keys()].filter((i) => n.name[i] === "w:sectPr");
  const sect = sects.at(-1);
  if (sect === undefined) return TEXT_WIDTH;
  const size = child(n, sect, "w:pgSz");
  const margin = child(n, sect, "w:pgMar");
  const page = size < 0 ? null : intAttr(n, size, "w", "w");
  if (page === null) return TEXT_WIDTH;
  const side = (k: string): number => (margin < 0 ? 0 : (intAttr(n, margin, "w", k) ?? 0));
  const width = page - side("left") - side("right");
  return width > 0 ? width : TEXT_WIDTH;
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Light single lines on every side: a new table's borders when the document has no table to follow. */
const LIGHT: Borders = Object.fromEntries(
  SIDES.map((side) => [side, { val: "single", sz: 4, color: "BFBFBF" }]),
);

/** A model table's properties a new table does not copy: its change record, its place and its indent. */
const OWN_PLACE = new Set(["w:tblPrChange", "w:tblpPr", "w:tblOverlap", "w:tblInd"]);

/** A table as wide as its grid. */
const autoWidth = (w: ReturnType<typeof wAt>): string =>
  `<${w.el("tblW")} ${w.el("w")}="0" ${w.el("type")}="auto"/>`;

/** A fixed layout: the widths hold, and a word longer than its column breaks, as Word lays a fixed table out. */
const fixedLayout = (w: ReturnType<typeof wAt>): string =>
  `<${w.el("tblLayout")} ${w.el("type")}="fixed"/>`;
/** The tblPr children that follow w:tblLayout (ECMA-376 Part 1 17.4.60's order). */
const AFTER_LAYOUT = new Set(["w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription"]);

/** A new table's own properties: a table style with Word's default look, then borders as markup; a fixed layout when
 * its words do not all fit; `room`, its cells' margins as markup. */
function ownProps(
  w: ReturnType<typeof wAt>,
  style: string | null,
  borders: string,
  fixed: boolean,
  room: string,
): string {
  const tblW = autoWidth(w);
  const look =
    `<${w.el("tblLook")} ${w.el("val")}="04A0" ${w.el("firstRow")}="1" ${w.el("lastRow")}="0" ` +
    `${w.el("firstColumn")}="1" ${w.el("lastColumn")}="0" ${w.el("noHBand")}="0" ${w.el("noVBand")}="1"/>`;
  const named =
    style === null ? "" : `<${w.el("tblStyle")} ${w.el("val")}="${escapeAttribute(style)}"/>`;
  return `${named}${tblW}${borders}${fixed ? fixedLayout(w) : ""}${room}${style === null ? "" : look}`;
}

const lightMarkup = (w: ReturnType<typeof wAt>): string => {
  const edge = (side: string): string =>
    `<${w.el(side)} ${w.el("val")}="single" ${w.el("sz")}="4" ${w.el("space")}="0" ${w.el("color")}="BFBFBF"/>`;
  return `<${w.el("tblBorders")}>${SIDES.map(edge).join("")}</${w.el("tblBorders")}>`;
};

/** The anchor of table `table` in the target's story. */
function anchorOfTable(t: Target, table: WTable): AnchorId | null {
  const k = t.story.story.blocks.findIndex(
    (b) => b.source.k === "tbl" && b.source.table.at === table.at,
  );
  return t.story.anchors[k] ?? null;
}

/** What the receipt says of a new table's finish: its header row's fill, and the columns ao right-aligned as figures. */
interface Finish {
  readonly shade: string | null;
  readonly right: readonly number[];
  readonly header: boolean;
}

/** What the receipt says of a new table. */
function lookNote(
  sheet: StyleSheet,
  t: Target,
  where: "before" | "after",
  style: string | null,
  borders: Borders,
  fit: FitLook,
  model: WTable | null,
  over: number,
  finish: Finish,
): ReceiptNote {
  const like = model === null ? null : anchorOfTable(t, model);
  const right = finish.right;
  return {
    note: "table_look",
    anchor: t.anchor,
    where,
    style: style === null ? null : displayName(sheet, style, style),
    borders: bordersText(borders),
    cells: paragraphStyleName(sheet, fit.cell.style),
    face: fit.face,
    points: fit.points,
    like,
    ...(over > 0 ? { over: Math.ceil(over / 20) } : {}),
    ...(finish.shade === null ? {} : { shade: finish.shade }),
    ...(right.length === 0 ? {} : { right }),
    header: finish.header,
  };
}

/** A look and the receipt's note on it. */
export interface NewLook {
  readonly look: TableLook;
  readonly note: ReceiptNote;
  /** A built-in table style the new table names, added untracked, and its note. */
  readonly defines?: readonly Definition[];
  readonly added?: readonly ReceiptNote[];
}

/** The style a new table names, the sheet that defines it, and a built-in's definition and note to add. */
function askedStyle(
  c: Context,
  name: string | undefined,
): Found<{
  readonly id: string | null;
  readonly sheet: StyleSheet;
  readonly added: Pick<NewLook, "defines" | "added">;
}> {
  if (name === undefined) return found({ id: null, sheet: c.wdoc.sheet, added: {} });
  const s = tableStyleOf(c, name);
  if (!s.ok) return s;
  const { id, sheet, defines, notes } = s.value;
  return found({ id, sheet, added: defines.length === 0 ? {} : { defines, added: notes } });
}

const AROUND = new Set(["w:rFonts", "w:sz", "w:szCs"]);

/**
 * With no table to follow, a new table's cells take the face and size of the nearest line of words of the default
 * style around it.
 */
function aroundFace(c: Context, t: Target, look: FitLook, model: WTable | null): FitLook {
  if (model !== null) return look;
  const at = t.block.source.k === "p" ? t.block.source.para.at : 0;
  const near = usualLook(c.wdoc, t.story.story.part, c.wdoc.sheet.defaultParagraph, false, at);
  const run = near.run.filter((x) => AROUND.has(x.name));
  if (run.length === 0) return look;
  const half = Number(/w:val="(\d+)"/u.exec(run.find((x) => x.name === "w:sz")?.xml ?? "")?.[1]);
  const face = /w:ascii="([^"]+)"/u.exec(run.find((x) => x.name === "w:rFonts")?.xml ?? "")?.[1];
  return {
    ...look,
    cell: { ...look.cell, run },
    points: Number.isFinite(half) && half > 0 ? half / 2 : look.points,
    face: face ?? look.face,
  };
}

/** How the new table looks: like the table `like` names, or fitted to the document; `widths` as stated. */
export function lookOf(
  c: Context,
  t: Target,
  where: "before" | "after",
  like: AnchorId | undefined,
  rows: readonly (readonly string[])[],
  path: string,
  asked: Pick<NewBlock, "widths" | "tableStyle" | "fills" | "layout" | "lined" | "parted"> = {},
): Found<NewLook> {
  const story = c.wdoc.stories.find((s) => s.part === t.story.story.part);
  if (story === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
  const n = story.named;
  const named = askedStyle(c, asked.tableStyle);
  if (!named.ok) return named;
  const sheet = named.value.sheet;
  if (asked.layout === true) {
    // Word's Normal Table draws no lines, whatever the document's default table style draws.
    const bare = asked.tableStyle === undefined ? askedStyle(c, NO_LINES) : named;
    return bare.ok ? found(layoutLook(c, t, n, where, rows, bare.value, asked)) : bare;
  }
  if (like !== undefined && named.value.id === null)
    return likeLook(c, t, n, where, like, path, rows, asked);
  const w = wAt(n.t, t.block.source.k === "p" ? t.block.source.para.at : n.t.root);
  const used = named.value.id ?? documentTableStyle(c.wdoc);
  const model = modelTable(story.blocks, used);
  // With no table to follow, a table style the file defines for its tables and no table uses yet, as a template's.
  const style = used ?? (model === null ? spareTableStyle(c.wdoc) : null);
  // The model's own borders, when it is of the new table's style or both have none; light lines with no table.
  const follows = model !== null && model.styleId === style;
  const own = follows ? child(n, child(n, model.at, "w:tblPr"), "w:tblBorders") : -1;
  const light = style === null && !follows;
  const borders = light ? lightMarkup(w) : own < 0 ? "" : source(n, own);
  const shown = {
    ...styleBorders(sheet, style),
    ...(light ? LIGHT : readBorders(n, own)),
  };
  // With no table to follow, cells take no space after from Normal but room from the table (table-finish.ts), and
  // the header row a shade where the model shades none of its cells; a model table's cells keep their own spacing.
  const cells = aroundFace(c, t, cellLookOf(sheet, n, model, style), model);
  const tight = (cell: FitLook["cell"]): FitLook["cell"] =>
    model === null ? { ...cell, after: 0 } : cell;
  const fills = (asked.fills ?? []).slice(0, rows[0]?.length ?? 0);
  const shaded = fills.some((f) => f !== null && f !== undefined);
  const shade = light && !shaded ? headerShade(c.wdoc) : null;
  const head =
    cells.head ?? (shade === null ? null : { cell: cells.cell, props: shadeMarkup(w, shade) });
  const fit = {
    ...cells,
    cell: tight(cells.cell),
    head: head === null ? null : { ...head, cell: tight(head.cell) },
  };
  const text = textWidth(c);
  const weights = asked.widths ?? contentWeights(rows);
  const floors = wordFloors(rows, fit.points);
  const over = overBy(floors, text);
  // A style of the file's own with no table of it to follow is the look: ao's figure alignment stays out.
  const plain = style === null || follows || isWordTable(sheet, style);
  const finish = finishCells(rows, true, follows ? { n, table: model } : null, plain);
  return found({
    look: {
      tblPr: ownProps(w, style, borders, over > 0, light ? cellRoom(w) : ""),
      widths: fitted(weights, floors, text),
      header: true,
      cell: fit.cell,
      head: fit.head,
      cells: finish.cells,
    },
    note: lookNote(sheet, t, where, style, shown, fit, model, over, {
      shade: cells.head === null ? (shade ?? sameFill(fills)) : null,
      right: finish.right,
      header: true,
    }),
    ...named.value.added,
  });
}

/** The built-in table style a layout table takes: Word's own, which draws no lines. */
const NO_LINES = "Normal Table";

/**
 * A table that lays out the document's own lines (NewBlock.layout): the style asked for, else Normal Table; no header
 * row, no first-row look, no shade, no figure alignment; its columns equal, but as the widths asked or a longest word
 * needs; its cells in the face around it, spaced as their paragraphs are. A ruled one has room from the table above and
 * below its cells' words, and so has one whose rows are blocks (NewBlock.parted), which the room parts; one of rows of
 * one line a cell that draws no lines has none, as Word's Normal Table has none, so they sit as the lines would.
 */
function layoutLook(
  c: Context,
  t: Target,
  n: Named,
  where: "before" | "after",
  rows: readonly (readonly string[])[],
  named: {
    readonly id: string | null;
    readonly sheet: StyleSheet;
    readonly added: Pick<NewLook, "defines" | "added">;
  },
  asked: Pick<NewBlock, "widths" | "lined" | "parted">,
): NewLook {
  const w = wAt(n.t, t.block.source.k === "p" ? t.block.source.para.at : n.t.root);
  const style = named.id;
  const fit = aroundFace(c, t, cellLookOf(named.sheet, n, null, style), null);
  const text = textWidth(c);
  const floors = wordFloors(rows, fit.points);
  const over = overBy(floors, text);
  const drawn = Object.values(styleBorders(named.sheet, style));
  const ruled =
    asked.lined?.lines !== false && drawn.some((e) => e.val !== "nil" && e.val !== "none");
  const props = ownProps(w, style, "", over > 0, ruled || asked.parted ? cellRoom(w) : "");
  const finish = finishCells(rows, false, null, true);
  return {
    look: {
      tblPr: noFirstRow(props),
      widths: fitted(asked.widths ?? (rows[0] ?? []).map(() => 1), floors, text),
      header: false,
      cell: fit.cell,
      head: null,
      cells: finish.cells,
    },
    note: lookNote(
      named.sheet,
      t,
      where,
      style,
      styleBorders(named.sheet, style),
      fit,
      null,
      over,
      {
        shade: null,
        right: [],
        header: false,
      },
    ),
    ...named.added,
  };
}

/** A table's properties with its style's first-row look off: tblLook's firstRow, and bit 0x0020 of its w:val. */
export function noFirstRow(tblPr: string): string {
  return tblPr.replace(/<((?:\w+:)?)tblLook\b[^>]*\/>/u, (look, ns: string) =>
    look
      .replace(new RegExp(`${ns}firstRow="[^"]*"`, "u"), `${ns}firstRow="0"`)
      .replace(new RegExp(`${ns}val="([0-9A-Fa-f]{4})"`, "u"), (_, hex: string) => {
        const bits = Number.parseInt(hex, 16) & ~0x0020;
        return `${ns}val="${bits.toString(16).toUpperCase().padStart(4, "0")}"`;
      }),
  );
}

/** The fill every header cell the model shades holds, as the receipt says it; null where they differ or none does. */
function sameFill(fills: readonly (string | null | undefined)[]): string | null {
  const first = fills[0];
  if (first === null || first === undefined || first.toLowerCase() === "none") return null;
  return fills.every((f) => f?.toUpperCase() === first.toUpperCase()) ? first.toUpperCase() : null;
}

/**
 * The properties a new table takes from the model table `tblPr` (-1: none): all but its place, indent and width, which
 * can carry it past the margins (335 twips); fixed when `fixed`.
 */
function likeProps(n: Named, tblPr: number, fixed: boolean): string {
  if (tblPr < 0) return "";
  const w = wAt(n.t, tblPr);
  const kids = children(n, tblPr).filter((x) => !OWN_PLACE.has(n.name[x] ?? ""));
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

/** A table like the one `like` names: its properties, its widths fitted to the text width, its cells' look. */
function likeLook(
  c: Context,
  t: Target,
  n: Named,
  where: "before" | "after",
  like: AnchorId,
  path: string,
  rows: readonly (readonly string[])[],
  asked: Pick<NewBlock, "widths">,
): Found<NewLook> {
  const part = t.story.story.part;
  const located = locateTarget(c, like);
  if (!located.ok) return located;
  const s = located.value.block.source;
  if (s.k !== "tbl" || located.value.story.story.part !== part)
    return refuse(issue(path, `{${like}} is not a table of this story`, "the anchor of a table"));
  const tbl = s.table.at;
  const tblPr = child(n, tbl, "w:tblPr");
  const grid = child(n, tbl, "w:tblGrid");
  const spans = [tblPr, grid].filter((x) => x >= 0).map((x) => spanOf(n, x));
  const stop = pendingIn(c, part, spans, like);
  if (stop !== null) return refuse(stop);
  // A new table sits in the text, as wide as its grid: the model's width, indent and floating place, which can carry
  // it past the margins (335 twips), stay with the model.
  const columns = rows[0]?.length ?? 0;
  const widths = gridWidths(n, tbl);
  const text = textWidth(c);
  const total = Math.min(widths.reduce((a, b) => a + b, 0) || text, text);
  const fit = cellLookOf(c.wdoc.sheet, n, s.table, s.table.styleId);
  // Another column count shares the width by content.
  const weights = asked.widths ?? (widths.length === columns ? widths : contentWeights(rows));
  const floors = wordFloors(rows, fit.points);
  const within = asked.widths === undefined ? total : text;
  const over = overBy(floors, within);
  const props = likeProps(n, tblPr, over > 0);
  const borders = {
    ...styleBorders(c.wdoc.sheet, s.table.styleId),
    ...readBorders(n, child(n, tblPr, "w:tblBorders")),
  };
  const header = s.table.rows[0]?.header === true;
  const finish = finishCells(rows, header, { n, table: s.table }, true);
  return found({
    look: {
      tblPr: props,
      widths: fitted(weights, floors, within),
      header,
      cell: fit.cell,
      head: fit.head,
      cells: finish.cells,
    },
    note: lookNote(c.wdoc.sheet, t, where, s.table.styleId, borders, fit, s.table, over, {
      shade: null,
      right: finish.right,
      header,
    }),
  });
}

/**
 * The paragraph a new table beside paragraph `p` needs, since Word joins two tables that touch and ends a cell, a
 * note and the body with a paragraph. "split": after a paragraph that ends its container or comes before a
 * table, the paragraph is split as Insert Table splits it, and a paragraph holding its mark follows the table.
 * "lead": before a paragraph that follows a table, an empty inserted paragraph goes before the new table. "trail":
 * before a table, an empty inserted paragraph goes after the new table.
 */
export type TableGap = "none" | "split" | "lead" | "trail";

/** The w:tbl just after (or before) paragraph `p` of `t`'s story, which a new table there would touch; -1: none. */
export function tableBeside(c: Context, t: Target, p: number, where: "before" | "after"): number {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (n === undefined) return -1;
  const siblings = children(n, n.t.parent[p] ?? -1).filter((x) => BLOCKS.has(n.name[x] ?? ""));
  const beside = siblings[siblings.indexOf(p) + (where === "after" ? 1 : -1)];
  return beside !== undefined && n.name[beside] === "w:tbl" ? beside : -1;
}

export function newTablePlace(
  c: Context,
  t: Target,
  p: number,
  where: "before" | "after",
): Found<TableGap> {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (n === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
  const siblings = children(n, n.t.parent[p] ?? -1).filter((x) => BLOCKS.has(n.name[x] ?? ""));
  const at = siblings.indexOf(p);
  const beside = siblings[where === "after" ? at + 1 : at - 1];
  const table = beside !== undefined && n.name[beside] === "w:tbl";
  if (where === "after") return found(beside === undefined || table ? "split" : "none");
  return found(table ? "lead" : "none");
}
