// Whether a table's rows may break across pages: Word's "allow row to break across pages", w:cantSplit in a row's
// w:trPr (ECMA-376 17.4.6). doc.format's table action sets it at a table's anchor, for every row, or at a row's;
// the folder's [rows whole] on a table's line sets it for every row.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, SetTable } from "@agentic-office/types";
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
}

const issue = (index: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

/** The table at `t`: a table's anchor, or a row's for breakAcrossPages alone. */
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
  return found({ table: s.table, anchor, path: table.path, rows: [s.row] });
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The w:trPr children a property change writes: its insertion and deletion marks stay where they are (props.ts). */
const OWN = ["w:trPrChange", "w:ins", "w:del"];

/** What a format asks of one row: w:cantSplit (`whole`), w:tblHeader (`header`); absent leaves it as it is. */
interface RowAsk {
  readonly whole?: boolean;
  readonly header?: boolean;
}

/** A row's new w:trPr properties with what `ask` sets; null when the row has that already. */
function rowProps(n: Named, row: WRow, ask: RowAsk): string | null {
  const whole = ask.whole !== undefined && ask.whole !== row.whole;
  const header = ask.header !== undefined && ask.header !== row.header;
  if (!whole && !header) return null;
  const drop = new Set([
    ...OWN,
    ...(whole ? ["w:cantSplit"] : []),
    ...(header ? ["w:tblHeader"] : []),
  ]);
  const trPr = child(n, row.at, "w:trPr");
  const kids = trPr < 0 ? [] : children(n, trPr);
  const kept = kids.filter((x) => !drop.has(n.name[x] ?? "")).map((x) => source(n, x));
  const w = wAt(n.t, row.at);
  return [
    ...kept,
    ...(whole && ask.whole === true ? [`<${w.el("cantSplit")}/>`] : []),
    ...(header && ask.header === true ? [`<${w.el("tblHeader")}/>`] : []),
  ].join("");
}

/**
 * Each row whose w:trPr the format changes, with its new children: every row's w:cantSplit for `breaks`, and the first
 * row's w:tblHeader for `header`.
 */
export function rowChanges(
  n: Named,
  rows: readonly WRow[],
  breaks: boolean | undefined,
  header?: boolean,
): readonly { readonly row: number; readonly trPr: string }[] {
  return rows.flatMap((r, k) => {
    const ask: RowAsk = {
      ...(breaks === undefined ? {} : { whole: !breaks }),
      ...(header === undefined || k > 0 ? {} : { header }),
    };
    const trPr = rowProps(n, r, ask);
    return trPr === null ? [] : [{ row: r.at, trPr }];
  });
}
