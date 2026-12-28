// A table's copy at another place, all of it a tracked insertion: its properties, grid, rows, cells and paragraphs as they
// now read, each word in the run that holds it (own-runs.ts). The revisions are the old place's: a row, a cell or words
// a pending change takes out stay behind, one it puts in comes plain, and no property's change comes with it.
import type { TurnStamp } from "@agentic-office/types";
import { child, children, type Named, type WCell, type WRow, type WTable } from "../../wml/index.ts";
import { elementRange } from "../../xml/index.ts";
import { newParagraphs } from "./blocks.ts";
import type { RevisionIds } from "./ids.ts";
import { ownRuns } from "./own-runs.ts";
import { cellProps, rowProps } from "./tables.ts";
import { markRevision, wAt } from "./xml.ts";

export interface TableCopy {
  readonly xml: string;
  /** The rows, cells, paragraphs and tables in cells it copies, by where each stands. */
  readonly kept: ReadonlySet<number>;
}

const goes = (kind: string | undefined): boolean => kind === "del" || kind === "moveFrom";

/** A properties element of `el` without its pending change, as markup; "" for none. */
function propsOf(n: Named, el: number, name: string): string {
  const pr = child(n, el, name);
  if (pr < 0) return "";
  const r = elementRange(n.t, pr);
  const whole = n.t.source.slice(r.from, r.to);
  const change = children(n, pr).find((c) => n.name[c] === `${name}Change`);
  if (change === undefined) return whole;
  const x = elementRange(n.t, change);
  return whole.slice(0, x.from - r.from) + whole.slice(x.to - r.from);
}

/** `t` as a tracked insertion, in the namespace of element `at`, which it goes beside. */
export function tableCopy(n: Named, t: WTable, at: number, ids: RevisionIds, stamp: TurnStamp): TableCopy {
  const { table, kept } = copier(n, at, ids, stamp);
  return { xml: table(t), kept };
}

/** A row's copy, as a table's own rows are copied, for a place in the same table. */
export function rowCopy(n: Named, r: WRow, at: number, ids: RevisionIds, stamp: TurnStamp): TableCopy {
  const { row, kept } = copier(n, at, ids, stamp);
  return { xml: row(r), kept };
}

function copier(n: Named, at: number, ids: RevisionIds, stamp: TurnStamp) {
  const w = wAt(n.t, at);
  const kept = new Set<number>();
  const paragraph = (p: number, mark: string | undefined): string => {
    const words = ownRuns(n, p, (runs) => runs, false);
    // A paragraph whose mark a pending change takes out, its words with it, is none of the table as it reads.
    return goes(mark) && words === "" ? "" : written(p, words);
  };
  const written = (p: number, words: string): string => {
    kept.add(p);
    return newParagraphs(n, p, [p], [words], ids, stamp, null, ["own"]);
  };
  const cell = (c: WCell): string => {
    if (goes(c.mark?.kind)) return "";
    kept.add(c.at);
    const blocks = c.blocks.map((b) =>
      b.k === "p" ? paragraph(b.at, b.mark?.kind) : b.k === "tbl" ? table(b) : "",
    );
    // A cell ends with a paragraph, though a pending change takes every one it had.
    const last = c.blocks.findLast((b) => b.k === "p");
    if (blocks.join("") === "" && last !== undefined) blocks.push(written(last.at, ""));
    return `<${w.el("tc")}><${w.el("tcPr")}>${cellProps(n, c.at)}</${w.el("tcPr")}>${blocks.join("")}</${w.el("tc")}>`;
  };
  const row = (r: WRow): string => {
    if (goes(r.mark?.kind)) return "";
    kept.add(r.at);
    const cells = r.cells.map(cell).join("");
    const trPr = `<${w.el("trPr")}>${rowProps(n, r.at)}${markRevision(w, "ins", ids, stamp)}</${w.el("trPr")}>`;
    return `<${w.el("tr")}>${propsOf(n, r.at, "w:tblPrEx")}${trPr}${cells}</${w.el("tr")}>`;
  };
  const table = (x: WTable): string => {
    kept.add(x.at);
    const head = `${propsOf(n, x.at, "w:tblPr")}${propsOf(n, x.at, "w:tblGrid")}`;
    return `<${w.el("tbl")}>${head}${x.rows.map(row).join("")}</${w.el("tbl")}>`;
  };
  return { table, row, kept };
}
