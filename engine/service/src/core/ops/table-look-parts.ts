// What a new table's looks share (table-look.ts, table-like.ts): the text width they fit, the auto width and fixed
// layout they write, and the receipt's note on them.
import type { RefusalReason, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { Definition } from "../styles/define.ts";
import { paragraphStyleName, tableStyleName, type StyleSheet } from "../styles/index.ts";
import type { TableLook } from "../revisions/write/index.ts";
import type { wAt } from "../revisions/write/xml.ts";
import { child, type Named, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { elementRange } from "../xml/index.ts";
import type { FitLook } from "./table-fit.ts";
import type { NoHead } from "./table-form.ts";
import type { Context, Target } from "./targets.ts";

/** US Letter less one-inch margins, in twentieths of a point: the text width when the section names none. */
const TEXT_WIDTH = 9360;

/** A field of the call that names no such thing. */
export const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** The body's text width: its last section's page width less its left and right margins. */
export function textWidth(c: Context): number {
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

/** An element's markup as the part holds it. */
export const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A table as wide as its grid. */
export const autoWidth = (w: ReturnType<typeof wAt>): string =>
  `<${w.el("tblW")} ${w.el("w")}="0" ${w.el("type")}="auto"/>`;

/** A fixed layout: the widths hold, and a word longer than its column breaks, as Word lays a fixed table out. */
export const fixedLayout = (w: ReturnType<typeof wAt>): string =>
  `<${w.el("tblLayout")} ${w.el("type")}="fixed"/>`;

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

/** A look and the receipt's note on it. */
export interface NewLook {
  readonly look: TableLook;
  readonly note: ReceiptNote;
  /** A built-in table style the new table names, added untracked, and its note. */
  readonly defines?: readonly Definition[];
  readonly added?: readonly ReceiptNote[];
}

/** The anchor of table `table` in the target's story. */
function anchorOfTable(t: Target, table: WTable): AnchorId | null {
  const k = t.story.story.blocks.findIndex(
    (b) => b.source.k === "tbl" && b.source.table.at === table.at,
  );
  return t.story.anchors[k] ?? null;
}

/** What the receipt says of a new table's finish: its header row's fill, and the columns ao right-aligned as figures. */
export interface Finish {
  readonly shade: string | null;
  readonly right: readonly number[];
  readonly header: boolean;
  /** Why its first row is no header row, where its own words say so (table-form.ts). */
  readonly noHead?: NoHead;
  /** Whose whole look it has: a table's of the document, or one's of the file the document was made like. */
  readonly whose?: "table" | "file";
}

/** What the receipt says of a new table. */
export function lookNote(
  sheet: StyleSheet,
  t: Target,
  where: "before" | "after",
  style: string | null,
  lines: string,
  fit: FitLook,
  model: WTable | null,
  over: number,
  finish: Finish,
): ReceiptNote {
  const like = model === null || finish.whose === "file" ? null : anchorOfTable(t, model);
  const right = finish.right;
  return {
    note: "table_look",
    anchor: t.anchor,
    where,
    style: tableStyleName(sheet, style),
    ...(style === null ? { byDefault: true as const } : {}),
    borders: lines,
    cells: paragraphStyleName(sheet, fit.cell.style),
    face: fit.face,
    points: fit.points,
    like,
    ...(over > 0 ? { over: Math.ceil(over / 20) } : {}),
    ...(finish.shade === null ? {} : { shade: finish.shade }),
    ...(right.length === 0 ? {} : { right }),
    header: finish.header,
    ...(finish.noHead === undefined ? {} : { noHead: finish.noHead }),
    ...(finish.whose === undefined ? {} : { whose: finish.whose }),
  };
}
