// Whether a table's rows may break across pages: Word's "allow row to break across pages", w:cantSplit in a row's
// w:trPr (ECMA-376 17.4.6). doc.format's table action sets it at a table's anchor, for every row, or at a row's;
// the folder's [rows whole] on a table's line sets it for every row. A row's height, w:trHeight (17.4.81), is set the
// same way: at a table's anchor for every row, at a row's for that row.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, RowHeight, SetTable } from "@agentic-office/types";
import { heightXml } from "../revisions/write/tables.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named, type WRow, type WTable } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { found, refuse, type Found, type Target } from "./targets.ts";

/** The table a table format names, its anchor, and the rows a breakAcrossPages sets. */
export interface FormattedTable {
  readonly table: WTable;
  readonly anchor: AnchorId;
  /** The table block's path, whose blocks the format reshapes. */
  readonly path: readonly number[];
  readonly rows: readonly WRow[];
  /** The row a format of one row names: what it touches in its batch, where a table's format touches the table. */
  readonly row?: AnchorId;
}

const issue = (index: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

/** The table at `t`: a table's anchor, or a row's for breakAcrossPages and rowHeight alone. */
export function formattedTable(t: Target, op: SetTable, index: number): Found<FormattedTable> {
  const s = t.block.source;
  if (s.k === "tbl")
    return found({ table: s.table, anchor: t.anchor, path: t.block.path, rows: s.table.rows });
  if (s.k !== "row" || s.cell !== undefined)
    return refuse(issue(index, "anchor", `{${t.anchor}} is a ${t.block.kind}`, "a table's anchor"));
  if (
    op.tableStyle !== undefined ||
    op.borders !== undefined ||
    op.widths !== undefined ||
    op.headerRow !== undefined ||
    op.width !== undefined ||
    op.fixedColumns !== undefined ||
    op.gutter !== undefined ||
    op.cells !== undefined
  )
    return refuse(
      issue(
        index,
        "anchor",
        `{${t.anchor}} is a row`,
        "a table's anchor for tableStyle, borders, widths, headerRow or cells",
      ),
    );
  const blocks = t.story.story.blocks;
  const k = blocks.findIndex((b) => b.source.k === "tbl" && b.source.table.at === s.table.at);
  const anchor = t.story.anchors[k];
  const table = blocks[k];
  if (anchor === undefined || table === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: "a row with no table" });
  return found({ table: s.table, anchor, path: table.path, rows: [s.row], row: t.anchor });
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The w:trPr children a property change writes: its insertion and deletion marks stay where they are (props.ts). */
const OWN = ["w:trPrChange", "w:ins", "w:del"];

/**
 * What a format asks of one row: w:cantSplit (`whole`), w:tblHeader (`header`), w:trHeight (`height`, null for none);
 * absent leaves it as it is.
 */
interface RowAsk {
  readonly whole?: boolean;
  readonly header?: boolean;
  readonly height?: RowHeight | null;
}

/** Two heights as the file holds them, to the twentieth of a point. */
const sameHeight = (a: RowHeight | null, b: RowHeight | null): boolean =>
  a === null || b === null
    ? a === b
    : a.rule === b.rule && Math.round(a.points * 20) === Math.round(b.points * 20);

/** A row's new w:trPr properties with what `ask` sets; null when the row has that already. */
function rowProps(n: Named, row: WRow, ask: RowAsk): string | null {
  const whole = ask.whole !== undefined && ask.whole !== row.whole;
  const header = ask.header !== undefined && ask.header !== row.header;
  const height = ask.height !== undefined && !sameHeight(ask.height, row.height);
  if (!whole && !header && !height) return null;
  const drop = new Set([
    ...OWN,
    ...(whole ? ["w:cantSplit"] : []),
    ...(header ? ["w:tblHeader"] : []),
    ...(height ? ["w:trHeight"] : []),
  ]);
  const trPr = child(n, row.at, "w:trPr");
  const kids = trPr < 0 ? [] : children(n, trPr);
  const kept = kids.filter((x) => !drop.has(n.name[x] ?? "")).map((x) => source(n, x));
  const w = wAt(n.t, row.at);
  return [
    ...kept,
    ...(whole && ask.whole === true ? [`<${w.el("cantSplit")}/>`] : []),
    ...(height && ask.height !== undefined && ask.height !== null
      ? [heightXml(w, ask.height)]
      : []),
    ...(header && ask.header === true ? [`<${w.el("tblHeader")}/>`] : []),
  ].join("");
}

/**
 * Each row whose w:trPr the format changes, with its new children: every row's w:cantSplit for `breaks` and
 * w:trHeight for `height`, and the first row's w:tblHeader for `header`.
 */
export function rowChanges(
  n: Named,
  rows: readonly WRow[],
  breaks: boolean | undefined,
  header?: boolean,
  height?: RowHeight | null,
): readonly { readonly row: number; readonly trPr: string }[] {
  return rows.flatMap((r, k) => {
    const ask: RowAsk = {
      ...(breaks === undefined ? {} : { whole: !breaks }),
      ...(header === undefined || k > 0 ? {} : { header }),
      ...(height === undefined ? {} : { height }),
    };
    const trPr = rowProps(n, r, ask);
    return trPr === null ? [] : [{ row: r.at, trPr }];
  });
}
