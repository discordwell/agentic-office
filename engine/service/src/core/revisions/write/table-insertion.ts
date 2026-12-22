// A new table as a tracked insertion: its rows, each marked inserted in its w:trPr, and their cells (tables.ts newCell).
import type { RowHeight, TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { escapeAttribute, type XmlSplice } from "../../xml/index.ts";
import type { FieldCopy } from "../../ops/field-copy.ts";
import type { MarkedPieces } from "./blocks.ts";
import type { RevisionIds } from "./ids.ts";
import { afterMoved } from "./moves.ts";
import { bolded, heightXml, newCell, shdMarkup, type CellLook } from "./tables.ts";
import { noRoomBelow } from "./exact-row.ts";
import { markRevision, wAt } from "./xml.ts";

/** What a new table takes: its w:tblPr children as markup, each grid column's width, a header row. */
export interface TableLook {
  readonly tblPr: string;
  readonly widths: readonly number[];
  readonly header: boolean;
  readonly cell: CellLook;
  /** The header row's cells, when it has a look of its own: their look and fill (tcPr markup). */
  readonly head?: { readonly cell: CellLook; readonly props: string } | null;
  /** Every row but the last kept with the next, and each cell's space before and after (NewBlock.kept, cellSpace*). */
  readonly kept?: boolean;
  /** The last row kept with the next, kept or not: the paragraph after starts no page alone (NewBlock.withNext). */
  readonly withNext?: boolean;
  /** No row kept with the next by the rules below: its cells keep only as their paragraphs do (NewBlock.layout). */
  readonly ownKeeps?: boolean;
  readonly cellBefore?: number;
  readonly cellAfter?: number;
  /** Each row's cells' own look, by row and cell (ops/table-follow.ts). */
  readonly cells?: readonly (readonly CellFinish[])[];
  /** Each row's height, by row (NewBlock.heights); null or absent: as high as its words. */
  readonly heights?: readonly (RowHeight | null)[];
}

/** A new table's cell's own look: its paragraph's w:jc value (null: none), and its borders and the tcPr after the fill. */
export interface CellFinish {
  readonly jc: string | null;
  readonly borders: string;
  readonly rest: string;
  /** Its words are bold: a cell of a row that totals others. */
  readonly bold?: true;
}

/**
 * A new table beside element `at` (a w:p), holding `rows` of texts, every row a tracked insertion: Word records an
 * inserted table as its rows inserted, so rejecting them all takes the table. Each cell is one grid column wide, but one
 * that covers those after it in its row (`covered`, by row and cell); `merges`, row by row: cells merged down. No
 * row breaks across a page (Word's "allow row to break across pages" off): a row taller than a page still does. Kept
 * or not, the row before the last keeps with the last, so a table that runs onto a new page takes two rows there, but
 * in a sheet of labels, every row of exact height, which a page may break between any two of; and a header row keeps
 * with the row under it, so it ends no page alone. A row of exact height gives its cells no padding below
 * (exact-row.ts), so it draws as high as asked.
 */
export function tableInsertion(
  n: Named,
  at: number,
  where: "before" | "after",
  rows: readonly (readonly string[])[],
  ids: RevisionIds,
  stamp: TurnStamp,
  look: TableLook,
  marked: readonly (readonly (MarkedPieces | undefined)[])[] = [],
  fills: readonly (string | null)[] = [],
  copies?: ReadonlyMap<string, FieldCopy>,
  covered: readonly (readonly boolean[])[] = [],
  merges: readonly ("restart" | "continue" | null)[] = [],
): XmlSplice {
  const w = wAt(n.t, at);
  const width = rows[0]?.length ?? 0;
  const labels = rows.every((_, r) => look.heights?.[r]?.rule === "exact");
  const grid = look.widths.map((x) => `<${w.el("gridCol")} ${w.el("w")}="${x}"/>`).join("");
  const body = rows
    .map((texts, r) => {
      const header = look.header && r === 0 ? `<${w.el("tblHeader")}/>` : "";
      const mark = markRevision(w, "ins", ids, stamp);
      const head = look.header && r === 0 ? (look.head ?? null) : null;
      const height = look.heights?.[r];
      const exact = height !== undefined && height !== null && height.rule === "exact";
      const cellLook: CellLook = {
        ...(head?.cell ?? look.cell),
        keepNext:
          look.ownKeeps === true
            ? false
            : r < rows.length - 1
              ? look.kept === true || (r === rows.length - 2 && !labels) || header !== ""
              : look.withNext === true,
        ...(look.cellBefore === undefined ? {} : { before: look.cellBefore }),
        ...(look.cellAfter === undefined ? {} : { after: look.cellAfter }),
      };
      const cells = texts
        .map((text, k) => {
          // A cell merged across columns is as wide as all of them, and those it covers have no cell of their own.
          if (covered[r]?.[k] === true) return "";
          const next = texts.findIndex((_, j) => j > k && covered[r]?.[j] !== true);
          const span = (next < 0 ? texts.length : next) - k;
          const wide = look.widths.slice(k, k + span).reduce((a, b) => a + b, 0);
          const over = span > 1 ? `<${w.el("gridSpan")} ${w.el("val")}="${span}"/>` : "";
          const merge = merges[r * width + k] ?? null;
          const start = merge === "restart" ? ` ${w.el("val")}="restart"` : "";
          const down = merge === null ? "" : `<${w.el("vMerge")}${start}/>`;
          const tcW = `<${w.el("tcW")} ${w.el("w")}="${wide}" ${w.el("type")}="dxa"/>${over}${down}`;
          const fill = shdMarkup(n, at, fills[r * width + k]);
          const own = look.cells?.[r]?.[k];
          const given = `${tcW}${own?.borders ?? ""}${fill === "" ? (head?.props ?? "") : fill}${own?.rest ?? ""}`;
          const props = exact ? noRoomBelow(w, given) : given;
          const jc = own?.jc ?? null;
          const words = own?.bold === true ? { ...cellLook, run: bolded(w, cellLook.run) } : cellLook;
          const aligned: CellLook =
            jc === null
              ? words
              : {
                  ...words,
                  para: {
                    spacing: cellLook.para?.spacing ?? "",
                    jc: `<${w.el("jc")} ${w.el("val")}="${escapeAttribute(jc)}"/>`,
                  },
                };
          return newCell(n, at, props, "", text, ids, stamp, marked[r]?.[k], aligned, copies);
        })
        .join("");
      const high = height === undefined || height === null ? "" : heightXml(w, height);
      return `<${w.el("tr")}><${w.el("trPr")}><${w.el("cantSplit")}/>${high}${header}${mark}</${w.el("trPr")}>${cells}</${w.el("tr")}>`;
    })
    .join("");
  const table = `<${w.el("tbl")}><${w.el("tblPr")}>${look.tblPr}</${w.el("tblPr")}><${w.el("tblGrid")}>${grid}</${w.el("tblGrid")}>${body}</${w.el("tbl")}>`;
  const to = where === "before" ? (n.t.start[at] ?? 0) : afterMoved(n, at);
  return { from: to, to, text: table };
}
