// set_table's `cells`: a cell's own fill (w:shd) and its place in a vertical merge (w:vMerge), each cell one change
// of its w:tcPr, which Word records as a cell property change (w:tcPrChange, ECMA-376 17.13.5.38), as the column
// widths' cells are (table-set-widths.ts). A cell already as asked is left as it is.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, CellSet, SetTable } from "@agentic-office/types";
import { cellFill } from "../styles/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named, type WCell, type WTable } from "../wml/index.ts";
import { elementRange, escapeAttribute } from "../xml/index.ts";
import { spanOf, type Span } from "./table-guard.ts";
import { found, locateTarget, refuse, type Context, type Found } from "./targets.ts";

/** Each cell whose w:tcPr changes, with its new children, and the elements written, for the pending-change check. */
export interface CellsPlan {
  readonly cells: readonly { readonly cell: number; readonly tcPr: string }[];
  readonly spans: readonly Span[];
}

/** CT_TcPr's property children in schema order (ECMA-376 17.4.70). */
const ORDER = [
  "w:cnfStyle",
  "w:tcW",
  "w:gridSpan",
  "w:hMerge",
  "w:vMerge",
  "w:tcBorders",
  "w:shd",
  "w:noWrap",
  "w:tcMar",
  "w:textDirection",
  "w:tcFitText",
  "w:vAlign",
  "w:hideMark",
  "w:headers",
];
/** What a property change keeps in place and records apart (revisions/write/props.ts). */
const MARKS = new Set(["w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"]);

/** A refusal of op `index`'s cell `k`, by the path the folder maps to that cell's row line (session/trial.ts). */
const issue = (index: number, k: number, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].cells[${k}]`, problem, expected, didYouMean: null }],
});

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Each cell of the table by its row and first grid column. */
function placed(table: WTable): Map<WCell, { readonly row: number; readonly column: number }> {
  const out = new Map<WCell, { readonly row: number; readonly column: number }>();
  table.rows.forEach((r, row) => {
    let column = 1;
    for (const c of r.cells) {
      out.set(c, { row, column });
      column += c.span;
    }
  });
  return out;
}

/** The cell's new property children, or null when it is as `ask` says already. */
function nextProps(n: Named, c: WCell, ask: CellSet): string | null {
  const want = ask.fill === undefined || ask.fill === "none" ? ask.fill : ask.fill.toUpperCase();
  const fill = want === undefined || want === cellFill(n, c.at) ? null : want;
  const merge = ask.merge === undefined || ask.merge === (c.vmerge ?? "none") ? null : ask.merge;
  if (fill === null && merge === null) return null;
  const w = wAt(n.t, c.at);
  let items = children(n, child(n, c.at, "w:tcPr"))
    .filter((x) => !MARKS.has(n.name[x] ?? ""))
    .map((x) => ({ name: n.name[x] ?? "", xml: source(n, x) }));
  const put = (name: string, xml: string | null): void => {
    items = items.filter((x) => x.name !== name);
    if (xml !== null) items.push({ name, xml });
  };
  if (fill !== null)
    put(
      "w:shd",
      fill === "none"
        ? null
        : `<${w.el("shd")} ${w.el("val")}="clear" ${w.el("color")}="auto" ${w.el("fill")}="${escapeAttribute(fill)}"/>`,
    );
  if (merge !== null)
    put(
      "w:vMerge",
      merge === "none"
        ? null
        : merge === "restart"
          ? `<${w.el("vMerge")} ${w.el("val")}="restart"/>`
          : `<${w.el("vMerge")}/>`,
    );
  const rank = (name: string): number => {
    const at = ORDER.indexOf(name);
    return at < 0 ? ORDER.length : at;
  };
  return items
    .map((x, k) => ({ x, k }))
    .sort((a, b) => rank(a.x.name) - rank(b.x.name) || a.k - b.k)
    .map((e) => e.x.xml)
    .join("");
}

/** The cell `anchor` names, when it is a cell of `table`. */
function cellOf(
  c: Context,
  table: WTable,
  anchor: AnchorId,
  at: { readonly index: number; readonly k: number },
): Found<WCell> {
  const t = locateTarget(c, anchor);
  if (!t.ok) return t;
  const s = t.value.block.source;
  return s.k === "row" && s.cell !== undefined && s.table.at === table.at
    ? found(s.cell)
    : refuse(
        issue(at.index, at.k, `{${anchor}} is not a cell of the table`, "a cell's own anchor"),
      );
}

/** What `op.cells` changes in `table`, or why it cannot: a cell that joins no cell above it is refused. */
export function cellsPlan(
  c: Context,
  n: Named,
  table: WTable,
  op: SetTable,
  index: number,
): Found<CellsPlan> {
  const at = placed(table);
  const out: { cell: number; tcPr: string }[] = [];
  const spans: Span[] = [];
  for (const [k, ask] of (op.cells ?? []).entries()) {
    const cell = cellOf(c, table, ask.anchor, { index, k });
    if (!cell.ok) return cell;
    const place = at.get(cell.value);
    const above = place === undefined ? undefined : table.rows[place.row - 1];
    const joins = above?.cells.some(
      (x) => at.get(x)?.column === place?.column && x.span === cell.value.span,
    );
    if (ask.merge === "continue" && joins !== true)
      return refuse(
        issue(
          index,
          k,
          `{${ask.anchor}} has no cell of its columns above it to merge with`,
          "a cell under one that spans the same columns",
        ),
      );
    const tcPr = nextProps(n, cell.value, ask);
    if (tcPr === null) continue;
    out.push({ cell: cell.value.at, tcPr });
    const props = child(n, cell.value.at, "w:tcPr");
    spans.push(spanOf(n, props < 0 ? cell.value.at : props));
  }
  return found({ cells: out, spans });
}
