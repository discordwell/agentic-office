// What a new table looks like and where it may go. With `like`, or with no table yet in a file made like another whose
// tables it can follow, it looks as that table does (table-like.ts). Otherwise it fits the document (table-fit.ts): the
// style and borders of the document's tables, their cells' look, and widths across the text width from its content or as
// stated; with no table, a table style the file defines and no table uses. Its first row is a header row, since an
// accessibility check asks a new table for one, but where it names no column (table-form.ts). Its cells follow the table it follows, column by column (table-follow.ts); one with nothing to follow is
// finished as table-finish.ts says. A table that would touch another table or end its container gets a paragraph
// beside it (newTablePlace).
import type { AnchorId, NewBlock } from "@agentic-office/types";
import {
  bordersText,
  facesStated,
  readBorders,
  SIDES,
  styleBorders,
  type StyleSheet,
} from "../styles/index.ts";
import { bolded } from "../revisions/write/tables.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named, type WTable } from "../wml/index.ts";
import { escapeAttribute } from "../xml/index.ts";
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
import { LIGHT, tableStyleOf } from "./table-format.ts";
import { CELL_ROOM, cellRoom, headerShade, shadeMarkup } from "./table-finish.ts";
import { finishCells } from "./table-follow.ts";
import { formWidths, noHead } from "./table-form.ts";
import { likeLook, ownLook } from "./table-like.ts";
import { faced } from "./table-lined.ts";
import {
  autoWidth,
  fixedLayout,
  lookNote,
  noFirstRow,
  source,
  type NewLook,
} from "./table-look-parts.ts";
import { lineFloors } from "./table-one-line.ts";
import type { TableContext } from "./table-page.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";
import { usualLook } from "./usual.ts";

const BLOCKS = new Set(["w:p", "w:tbl", "w:sdt"]);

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

/**
 * The style a new table names, the sheet that defines it, and a built-in's definition and note to add. A name on its
 * ⟦table⟧ line that is no style's is as none: the table is written, and its note says so (table-lined.ts).
 */
function askedStyle(
  c: Context,
  name: string | undefined,
  lined?: NewBlock["lined"],
): Found<{
  readonly id: string | null;
  readonly sheet: StyleSheet;
  readonly added: Pick<NewLook, "defines" | "added">;
}> {
  if (name === undefined) return found({ id: null, sheet: c.wdoc.sheet, added: {} });
  const s = tableStyleOf(c, name);
  if (!s.ok) return lined === undefined ? s : askedStyle(c, undefined);
  const { id, sheet, defines, notes } = s.value;
  return found({ id, sheet, added: defines.length === 0 ? {} : { defines, added: notes } });
}

const AROUND = new Set(["w:rFonts", "w:sz", "w:szCs", "w:lang"]);

/**
 * With no table to follow, a new table's cells take the face, size and language of the nearest line of words of the default
 * style around it.
 */
function aroundFace(c: Context, t: Target, look: FitLook, model: WTable | null): FitLook {
  if (model !== null) return look;
  const at = t.block.source.k === "p" ? t.block.source.para.at : 0;
  const spot = { at, after: false, kind: "plain" } as const;
  const near = usualLook(c.wdoc, t.story.story.part, c.wdoc.sheet.defaultParagraph, false, spot);
  const run = near.run.filter((x) => AROUND.has(x.name));
  if (run.length === 0) return look;
  const half = Number(/w:val="(\d+)"/u.exec(run.find((x) => x.name === "w:sz")?.xml ?? "")?.[1]);
  const fonts = run.find((x) => x.name === "w:rFonts")?.xml ?? "";
  return {
    ...look,
    cell: { ...look.cell, run },
    points: Number.isFinite(half) && half > 0 ? half / 2 : look.points,
    faces: { ...look.faces, ...facesStated(c.wdoc.sheet, fonts) },
  };
}

const lightMarkup = (w: ReturnType<typeof wAt>): string => {
  const edge = (side: string): string =>
    `<${w.el(side)} ${w.el("val")}="single" ${w.el("sz")}="4" ${w.el("space")}="0" ${w.el("color")}="BFBFBF"/>`;
  return `<${w.el("tblBorders")}>${SIDES.map(edge).join("")}</${w.el("tblBorders")}>`;
};

/** How the new table looks: like the table `like` names, or fitted to the document; `widths` as stated. */
export function lookOf(
  c: TableContext,
  t: Target,
  where: "before" | "after",
  like: AnchorId | undefined,
  rows: readonly (readonly string[])[],
  path: string,
  asked: Pick<
    NewBlock,
    "widths" | "tableStyle" | "fills" | "layout" | "lined" | "parted" | "replaces"
  > = {},
): Found<NewLook> {
  const story = c.wdoc.stories.find((s) => s.part === t.story.story.part);
  if (story === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
  const n = story.named;
  const named = askedStyle(c, asked.tableStyle, asked.lined);
  if (!named.ok) return named;
  const sheet = named.value.sheet;
  if (asked.layout === true) {
    // Word's Normal Table draws no lines, whatever the document's default table style draws.
    const bare = asked.tableStyle === undefined ? askedStyle(c, NO_LINES) : named;
    return bare.ok ? found(layoutLook(c, t, n, where, rows, bare.value, asked)) : bare;
  }
  if (like !== undefined && named.value.id === null)
    return likeLook(c, t, n, where, like, path, rows, asked);
  const theirs =
    modelTable(story.blocks, null) === null
      ? ownLook(c, t, where, rows, named.value.id, asked)
      : null;
  if (theirs !== null) return found(theirs);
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
  // With no table to follow, nor a look of its own from a style, cells take no space after from Normal but room from
  // the table, and the header row bold words on a shade, where the table's lines shade none of its cells
  // (table-finish.ts); a model table's cells keep their own spacing.
  const plain = style === null || follows || isWordTable(sheet, style);
  const dressed = c.tablesAsTyped !== true;
  const finished = model === null && plain && dressed;
  // One row alone, a box round some words, is no header of anything.
  const heads = finished && rows.length > 1;
  const around = aroundFace(c, t, cellLookOf(sheet, n, model, style), model);
  const cells = faced(w, sheet, around, asked.lined?.face, style);
  const tight = (cell: FitLook["cell"]): FitLook["cell"] =>
    model === null ? { ...cell, after: 0 } : cell;
  const fills = (asked.fills ?? []).slice(0, rows[0]?.length ?? 0);
  const shaded = fills.some((f) => f !== null && f !== undefined);
  const shade = (finished || light) && !shaded ? headerShade(c.wdoc) : null;
  const head = finished
    ? {
        cell: heads ? { ...cells.cell, run: bolded(w, cells.cell.run) } : cells.cell,
        props: shade === null ? "" : shadeMarkup(w, shade),
      }
    : (cells.head ?? (shade === null ? null : { cell: cells.cell, props: shadeMarkup(w, shade) }));
  const fit = {
    ...cells,
    cell: tight(cells.cell),
    head: head === null ? null : { ...head, cell: tight(head.cell) },
  };
  const text = c.text.width;
  const none = noHead(rows);
  const header = none === null;
  const headed = asked.lined?.header ?? header;
  const sides = 2 * CELL_ROOM.left;
  const stated = asked.widths ?? formWidths(rows, fit, sides, text);
  const floors = wordFloors(rows, fit.points);
  const over = overBy(floors, text);
  const widths =
    stated === null
      ? fitted(contentWeights(rows), lineFloors(rows, fit, sides, text, headed), text)
      : fitted(stated, floors, text);
  // A style of the file's own with no table of it to follow is the look: ao's figure alignment stays out.
  const finish = finishCells(rows, headed, follows ? { n, table: model } : null, plain, plain && dressed ? w : null);
  const says = header || asked.lined?.header === true;
  const tblPr = ownProps(w, style, borders, over > 0, finished || light ? cellRoom(w) : "");
  return found({
    look: {
      tblPr: says ? tblPr : noFirstRow(tblPr),
      widths,
      header,
      cell: fit.cell,
      head: fit.head,
      cells: finish.cells,
    },
    note: lookNote(sheet, t, where, style, bordersText(shown), fit, model, over, {
      words: rows,
      shade: says && cells.head === null ? (shade ?? sameFill(fills)) : null,
      right: finish.right,
      header,
      ...(heads && says ? { bold: true as const } : {}),
      totals: finish.totals,
      ...(none === null ? {} : { noHead: none }),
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
  c: TableContext,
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
  const around = aroundFace(c, t, cellLookOf(named.sheet, n, null, style), null);
  const fit = faced(w, named.sheet, around, asked.lined?.face, style);
  const text = c.text.width;
  const floors = wordFloors(rows, fit.points);
  const over = overBy(floors, text);
  const drawn = Object.values(styleBorders(named.sheet, style));
  const ruled =
    asked.lined?.lines !== false && drawn.some((e) => e.val !== "nil" && e.val !== "none");
  const props = ownProps(w, style, "", over > 0, ruled || asked.parted ? cellRoom(w) : "");
  const finish = finishCells(rows, false, null, true, null);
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
      bordersText(styleBorders(named.sheet, style)),
      fit,
      null,
      over,
      {
        words: rows,
        shade: null,
        right: [],
        header: false,
      },
    ),
    ...named.added,
  };
}

/** The fill every header cell the model shades holds, as the receipt says it; null where they differ or none does. */
function sameFill(fills: readonly (string | null | undefined)[]): string | null {
  const first = fills[0];
  if (first === null || first === undefined || first.toLowerCase() === "none") return null;
  return fills.every((f) => f?.toUpperCase() === first.toUpperCase()) ? first.toUpperCase() : null;
}

/**
 * The paragraph a new table beside paragraph `p` needs, since Word joins two tables that touch and ends a cell, a
 * note and the body with a paragraph. "split": after a paragraph that ends its container or comes before a
 * table, the paragraph is split as Insert Table splits it, and a paragraph holding its mark follows the table.
 * "lead": before a paragraph that follows a table, an empty inserted paragraph goes before the new table. "trail":
 * before a table, an empty inserted paragraph goes after the new table; so it does after a paragraph whose own mark is
 * pending as inserted or moved there, since a split leaves that mark's paragraph behind once that is rejected.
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
  const mark = t.block.source.k === "p" ? t.block.source.para.mark?.kind : undefined;
  const added = mark === "ins" || mark === "moveTo";
  if (where === "after" && table && added) return found("trail");
  if (where === "after") return found(beside === undefined || table ? "split" : "none");
  return found(table ? "lead" : "none");
}
