// doc.format's table action: an existing table's style, one the document defines or Word's Table Grid or Normal Table,
// and its own borders, written as one change of its w:tblPr, which Word records as a table property change
// (w:tblPrChange, ECMA-376 17.13.5.36); and whether its rows break across pages (table-breaks.ts), a change of each
// row's w:trPr. A style alone takes off the table's own borders, which would hide the style's.
import type { ReceiptNote } from "@agentic-office/contracts";
import { ownStamp, type AnchorId, type OpId, type PartName, type SetTable } from "@agentic-office/types";
import { builtinNamed, builtinShown, builtinXml } from "../styles/builtins.ts";
import type { Definition } from "../styles/define.ts";
import {
  bordersText,
  findStyle,
  readBorders,
  SIDES,
  styleBorders,
  tableStyleName,
  type Borders,
  type StyleSheet,
} from "../styles/index.ts";
import { undoesChange } from "../revisions/write/props.ts";
import { wAt } from "../revisions/write/xml.ts";
import { withGutter } from "./table-gutter.ts";
import { attr, child, children, type Named } from "../wml/index.ts";
import { elementRange, escapeAttribute } from "../xml/index.ts";
import { withBuiltin } from "./first-use.ts";
import { formattedTable, rowChanges, type FormattedTable } from "./table-breaks.ts";
import { cellsPlan, unlined } from "./table-cell-looks.ts";
import { pendingIn, ROW_MARKS, spanOf } from "./table-guard.ts";
import { widthsPlan } from "./table-set-widths.ts";
import { spansPlan, type SpanPlan } from "./table-spans.ts";
import { found, locateTarget, refuse, type Context, type Found } from "./targets.ts";

export interface TableFormatPlan {
  readonly k: "tablefmt";
  readonly index: number;
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly part: PartName;
  /** The w:tbl element. */
  readonly table: number;
  /** The new w:tblPr's children, as markup; null when they stay. */
  readonly tblPr: string | null;
  /** Each row whose w:trPr changes (table-breaks.ts), with its new children. */
  readonly rows: readonly { readonly row: number; readonly trPr: string }[];
  /** Each row whose w:tblPrEx changes (table-cell-looks.ts unlined), with its new children. */
  readonly exceptions: readonly { readonly row: number; readonly tblPrEx: string }[];
  /** New column widths (table-set-widths.ts): the w:tblGrid's new children, null when they stay, and each cell's. */
  readonly grid: string | null;
  readonly cells: readonly { readonly cell: number; readonly tcPr: string }[];
  /** The cells that cover more or fewer columns (table-spans.ts). */
  readonly spans?: readonly SpanPlan[];
  /**
   * The table's rows, cells and paragraphs: a new table style can change what each shows (its marks against the
   * style's), so the effect guard reads them as reshaped.
   */
  readonly members: readonly AnchorId[];
  /**
   * The blocks it writes on, which no other write of its batch may (plan.ts overlap): a row's format its row; a table's
   * the table and each row whose w:trPr it writes too.
   */
  readonly touches: readonly AnchorId[];
  readonly notes: readonly ReceiptNote[];
  /** A built-in table style the document lacked, added untracked as Word adds it. */
  readonly defines?: readonly Definition[];
}

/** CT_TblPr's children in schema order. */
export const TBLPR_ORDER: readonly string[] = [
  "w:tblStyle",
  "w:tblpPr",
  "w:tblOverlap",
  "w:bidiVisual",
  "w:tblStyleRowBandSize",
  "w:tblStyleColBandSize",
  "w:tblW",
  "w:jc",
  "w:tblCellSpacing",
  "w:tblInd",
  "w:tblBorders",
  "w:shd",
  "w:tblLayout",
  "w:tblCellMar",
  "w:tblLook",
  "w:tblCaption",
  "w:tblDescription",
];

/** The borders a set_table writes; undefined writes none, "style" takes the table's own off. */
type Asked = SetTable["borders"];
export const EDGES: Readonly<Record<Exclude<Asked, undefined | "style">, string>> = {
  none: 'w:val="nil"',
  light: 'w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"',
  single: 'w:val="single" w:sz="4" w:space="0" w:color="auto"',
};

/** The light single lines on every side a new table has where the document has none to follow. */
export const LIGHT: Borders = Object.fromEntries(
  SIDES.map((side) => [side, { val: "single", sz: 4, color: "BFBFBF" }]),
);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A table style as a table takes it: its id, the sheet that defines it, and the built-in definition the write adds. */
export interface TableStyle {
  readonly id: string;
  readonly sheet: StyleSheet;
  readonly defines: readonly Definition[];
  readonly notes: readonly ReceiptNote[];
}

/**
 * The table style `name` names, by id or name: one the document defines, or Word's Table Grid or Normal Table, added
 * when the document lacks it.
 */
export function tableStyleOf(c: Context, name: string): Found<TableStyle> {
  const sheet = c.wdoc.sheet;
  const hit = findStyle(sheet, name, "table");
  if (hit.ok) return found({ id: hit.style.id, sheet, defines: [], notes: [] });
  const built = builtinNamed(name, "table");
  if (built !== null && sheet.byId.has(built.id))
    return found({ id: built.id, sheet, defines: [], notes: [] });
  if (built === null)
    return refuse({
      code: "style_not_found",
      style: name,
      type: "table",
      latent: hit.latent,
      candidates: hit.candidates,
    });
  return found({
    id: built.id,
    sheet: withBuiltin(sheet, built),
    defines: [{ k: "style", id: built.id, xml: builtinXml(sheet, built) }],
    notes: [{ note: "definition_added", what: "style", name: builtinShown(sheet, built) }],
  });
}

/** The w:tblW of a width set_table asks for: twentieths of a point, fiftieths of a percent, or auto. */
export function widthXml(w: ReturnType<typeof wAt>, width: NonNullable<SetTable["width"]> | null): string {
  const [v, type] =
    width === null
      ? [0, "auto"]
      : "points" in width
        ? [Math.round(width.points * 20), "dxa"]
        : [Math.round(width.percent * 50), "pct"];
  return `<${w.el("tblW")} ${w.el("w")}="${v}" ${w.el("type")}="${type}"/>`;
}

/**
 * The table's properties with `style`, `borders`, a new w:tblW, the asked width, fixed layout and gutter set, in schema
 * order; and what they show.
 */
function nextProps(
  n: Named,
  tbl: number,
  style: string | null,
  borders: Asked,
  tblW: string | null,
  laid: Pick<SetTable, "width" | "fixedColumns" | "gutter"> = {},
): { readonly xml: string; readonly own: boolean } {
  const w = wAt(n.t, tbl);
  const tblPr = child(n, tbl, "w:tblPr");
  let items = children(n, tblPr)
    .filter((x) => n.name[x] !== "w:tblPrChange")
    .map((x) => ({ name: n.name[x] ?? "", xml: source(n, x) }));
  const put = (name: string, xml: string | null): void => {
    items = items.filter((x) => x.name !== name);
    if (xml !== null) items.push({ name, xml });
  };
  if (style !== null)
    put("w:tblStyle", `<${w.el("tblStyle")} ${w.el("val")}="${escapeAttribute(style)}"/>`);
  if (borders !== undefined && borders !== "style") {
    const attrs = EDGES[borders].replace(/w:/gu, w.el(""));
    const sides = SIDES.map((s) => `<${w.el(s)} ${attrs}/>`).join("");
    put("w:tblBorders", `<${w.el("tblBorders")}>${sides}</${w.el("tblBorders")}>`);
  } else if (style !== null || borders === "style") put("w:tblBorders", null);
  if (tblW !== null) put("w:tblW", tblW);
  if (laid.width !== undefined) put("w:tblW", widthXml(w, laid.width));
  if (laid.fixedColumns !== undefined)
    put(
      "w:tblLayout",
      laid.fixedColumns ? `<${w.el("tblLayout")} ${w.el("type")}="fixed"/>` : null,
    );
  if (laid.gutter !== undefined) {
    const mar = items.find((x) => x.name === "w:tblCellMar")?.xml ?? "";
    const xml = withGutter(w, mar, laid.gutter);
    put("w:tblCellMar", xml === "" ? null : xml);
  }
  const rank = (name: string): number => {
    const at = TBLPR_ORDER.indexOf(name);
    return at < 0 ? TBLPR_ORDER.length : at;
  };
  const sorted = items
    .map((x, k) => ({ x, k }))
    .sort((a, b) => rank(a.x.name) - rank(b.x.name) || a.k - b.k)
    .map((e) => e.x.xml);
  return { xml: sorted.join(""), own: items.some((x) => x.name === "w:tblBorders") };
}

/** Whether the table holds the author's own pending change of its properties, which writing `tblPr` leaves pending. */
function underOwn(c: Context, n: Named, table: number, tblPr: string | null): boolean {
  const change = child(n, child(n, table, "w:tblPr"), "w:tblPrChange");
  if (change < 0 || !ownStamp(c.stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"))) return false;
  return tblPr === null || !undoesChange(n, table, "w:tblPr", tblPr);
}

/** The table's new properties (null when they stay), the style it names, and its borders as the note says them. */
interface TableProps {
  readonly tblPr: string | null;
  readonly style: TableStyle | null;
  readonly note: Extract<ReceiptNote, { note: "table_styled" }>;
}

function tableProps(
  c: Context,
  n: Named,
  at: FormattedTable,
  op: SetTable,
  tblW: string | null,
): Found<TableProps> {
  const style = op.tableStyle === undefined ? null : tableStyleOf(c, op.tableStyle);
  if (style !== null && !style.ok) return style;
  const table = at.table;
  const shown = style?.value.id ?? table.styleId;
  const sheet = style?.value.sheet ?? c.wdoc.sheet;
  // A table that shows lines again has its style's, or light ones, as a new table's, where its style draws none or it
  // names no style: a default table style's lines are not drawn everywhere on a table that does not name it.
  const named = style !== null || child(n, child(n, table.at, "w:tblPr"), "w:tblStyle") >= 0;
  const plain =
    op.borders === "style" &&
    (!named || bordersText(styleBorders(sheet, shown)) === "no borders");
  const borders: Asked = plain ? "light" : op.borders;
  const next = nextProps(n, table.at, style?.value.id ?? null, borders, tblW, op);
  const before = children(n, child(n, table.at, "w:tblPr"))
    .filter((x) => n.name[x] !== "w:tblPrChange")
    .map((x) => source(n, x))
    .join("");
  const asks =
    op.tableStyle !== undefined ||
    op.borders !== undefined ||
    tblW !== null ||
    op.width !== undefined ||
    op.fixedColumns !== undefined ||
    op.gutter !== undefined;
  const own: Borders = next.own ? ownBorders(n, table.at, borders) : {};
  const tblPr = asks && next.xml !== before ? next.xml : null;
  return found({
    tblPr,
    style: style?.value ?? null,
    note: {
      note: "table_styled",
      anchor: at.anchor,
      style: tableStyleName(sheet, shown),
      ...(shown === null ? { byDefault: true as const } : {}),
      borders: bordersText({ ...styleBorders(sheet, shown), ...own }),
      ...(underOwn(c, n, table.at, tblPr) ? { pending: true as const } : {}),
    },
  });
}

/** The plan of a table format on the table `op.anchor` names, or on its row for breakAcrossPages. */
export function resolveTableFormat(
  c: Context,
  op: SetTable,
  index: number,
  id: OpId,
): Found<TableFormatPlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const at = formattedTable(t, op, index);
  if (!at.ok) return at;
  const path = at.value.path;
  const inside = t.story.story.blocks.flatMap((b, k) => {
    const under = b.path.length > path.length && path.every((x, i) => b.path[i] === x);
    const a = t.story.anchors[k];
    const row = b.source.k === "row" ? b.source.row.at : -1;
    return under && a !== undefined ? [{ a, row }] : [];
  });
  const members = inside.map((m) => m.a);
  const rows = new Map(inside.flatMap((m) => (m.row < 0 ? [] : [[m.row, m.a] as const])));
  return formatTableAt(c, t.story.story.part, at.value, members, op, index, id, rows);
}

/**
 * The plan of a table format on `at`: a table by its anchor, or one a block content control holds, which writes under
 * the control's anchor (section-tables.ts). `members`: the blocks inside it, which the write reshapes.
 */
export function formatTableAt(
  c: Context,
  part: PartName,
  at: FormattedTable,
  members: readonly AnchorId[],
  op: SetTable,
  index: number,
  id: OpId,
  rowAnchors: ReadonlyMap<number, AnchorId> = new Map(),
): Found<TableFormatPlan> {
  const { table, rows } = at;
  const n = c.wdoc.stories.find((x) => x.part === part)?.named;
  if (n === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: "no part" });
  const rowed = rowChanges(n, rows, op.breakAcrossPages, op.headerRow, op.rowHeight);
  const own = rowed.flatMap((r) => rowAnchors.get(r.row) ?? []);
  const touches = at.row === undefined ? [at.anchor, ...own] : [at.row];
  const base = { k: "tablefmt" as const, index, op: id, anchor: at.anchor, part, touches };
  if (op.cells !== undefined) return cellsFormat(c, n, at, op, { ...base, members });
  const props = [table.at, ...rows.map((r) => r.at)]
    .map((el, k) => child(n, el, k === 0 ? "w:tblPr" : "w:trPr"))
    .filter((x) => x >= 0);
  const widths = widthsPlan(n, table, op, index);
  if (!widths.ok) return widths;
  const planned = widths.value.cells;
  const cells =
    op.borders === "none" ? unlined(n, table, planned) : { cells: planned, rows: [], spans: [] };
  const stop = pendingIn(
    c,
    part,
    [...props.map((x) => spanOf(n, x)), ...widths.value.spans, ...cells.spans],
    op.anchor,
    ROW_MARKS,
  );
  if (stop !== null) return refuse(stop);
  const look = tableProps(c, n, at, op, widths.value.tblW);
  if (!look.ok) return look;
  const unchanged =
    rowed.length === 0 &&
    widths.value.grid === null &&
    cells.cells.length === 0 &&
    cells.rows.length === 0;
  if (look.value.tblPr === null && unchanged)
    return refuse({ code: "no_change", index, why: "already_formatted" });
  const defines = look.value.style?.defines ?? [];
  const broke = rows.filter((r) => r.whole === op.breakAcrossPages).length;
  const rowNote =
    broke === 0 ? {} : { rows: { count: broke, whole: op.breakAcrossPages === false } };
  const headed =
    op.headerRow === undefined || rows[0] === undefined || rows[0].header === op.headerRow
      ? {}
      : { header: op.headerRow };
  return found({
    ...base,
    table: table.at,
    tblPr: look.value.tblPr,
    rows: rowed,
    exceptions: cells.rows,
    grid: widths.value.grid,
    cells: cells.cells,
    members,
    ...(defines.length === 0 ? {} : { defines }),
    notes: [...(look.value.style?.notes ?? []), { ...look.value.note, ...rowNote, ...headed }],
  });
}

/** A format of the cells alone (table-cell-looks.ts, table-spans.ts): no other field goes with it. */
function cellsFormat(
  c: Context,
  n: Named,
  at: FormattedTable,
  op: SetTable,
  base: Pick<TableFormatPlan, "k" | "index" | "op" | "anchor" | "part" | "members" | "touches">,
): Found<TableFormatPlan> {
  const { cells: _cells, op: _op, anchor: _anchor, ...rest } = op;
  const beside = Object.entries(rest).flatMap(([k, v]) => (v === undefined ? [] : [k]));
  if (beside.length > 0) {
    const [path, problem] = [`ops[${base.index}].cells`, `cells beside ${beside.join(", ")}`];
    const expected = "cells alone in its set_table";
    return refuse({ code: "invalid_input", issues: [{ path, problem, expected, didYouMean: null }] });
  }
  const spans = spansPlan(c, op, base.index);
  if (spans !== null && !spans.ok) return spans;
  const plan = spans === null ? cellsPlan(c, n, at.table, op, base.index) : found({ cells: [], spans: [] });
  if (!plan.ok) return plan;
  if (plan.value.cells.length === 0 && (spans === null || spans.value.length === 0))
    return refuse({ code: "no_change", index: base.index, why: "already_formatted" });
  const stop = pendingIn(c, base.part, plan.value.spans, op.anchor);
  if (stop !== null) return refuse(stop);
  return found({
    ...base,
    table: at.table.at,
    tblPr: null,
    rows: [],
    exceptions: [],
    grid: null,
    cells: plan.value.cells,
    ...(spans === null ? {} : { spans: spans.value }),
    notes: [],
  });
}

/** The table's own borders after the change: the asked ones, or those it keeps. */
function ownBorders(n: Named, tbl: number, asked: Asked): Borders {
  if (asked === undefined)
    return readBorders(n, child(n, child(n, tbl, "w:tblPr"), "w:tblBorders"));
  const color = asked === "light" ? "BFBFBF" : "auto";
  const edge =
    asked === "none" ? { val: "nil", sz: null, color: null } : { val: "single", sz: 4, color };
  return Object.fromEntries(SIDES.map((side) => [side, edge]));
}
