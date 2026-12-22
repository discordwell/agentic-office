// The side a table's first column stands at: the right one where its w:bidiVisual says so. A new table's is written into
// it; one of the file is changed so, in a tracked save as a change of the table, which Word counts with the same in each
// of its rows and cells (table-rows-change.ts), and which goes again where the table is turned back.
import type { TurnStamp } from "@agentic-office/types";
import type { RevisionIds } from "../revisions/write/index.ts";
import { madeProperties, savedProperties, undoesChange, untrackedProperties } from "../revisions/write/props.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named } from "../wml/index.ts";
import { toggleOn } from "../wml/names.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import { TBLPR_ORDER } from "./table-format.ts";
import { rowsChanged, rowsGivenBack } from "./table-rows-change.ts";

export function columnsFromRight(n: Named, table: number): boolean {
  const own = child(n, child(n, table, "w:tblPr"), "w:bidiVisual");
  return own >= 0 && toggleOn(n, own);
}

/** Table `table`'s properties with its first column at the right, or at the left, in schema order. */
function turned(n: Named, table: number, right: boolean): string {
  const w = wAt(n.t, table);
  const items = children(n, child(n, table, "w:tblPr"))
    .filter((c) => !["w:bidiVisual", "w:tblPrChange"].includes(n.name[c] ?? ""))
    .map((c) => {
      const r = elementRange(n.t, c);
      return { name: n.name[c] ?? "", xml: n.t.source.slice(r.from, r.to) };
    });
  const late = items.findIndex((x) => TBLPR_ORDER.indexOf(x.name) > TBLPR_ORDER.indexOf("w:bidiVisual"));
  const at = late < 0 ? items.length : late;
  const own = right ? `<${w.el("bidiVisual")}/>` : "";
  return [...items.slice(0, at).map((x) => x.xml), own, ...items.slice(at).map((x) => x.xml)].join("");
}

/** Puts table `table`'s first column at the right, or at the left; false where another author's change is in the way. */
export function turnColumns(
  n: Named,
  table: number,
  right: boolean,
  how: { readonly made: boolean; readonly direct: boolean; readonly ids: RevisionIds; readonly stamp: TurnStamp },
  out: XmlSplice[],
): boolean {
  const next = turned(n, table, right);
  const { made, direct, ids, stamp } = how;
  if (made) {
    out.push(madeProperties(n, table, "w:tblPr", next));
    return true;
  }
  if (undoesChange(n, table, "w:tblPr", next)) {
    rowsGivenBack(n, table, out, stamp);
    out.push(untrackedProperties(n, child(n, table, "w:tblPr"), next));
    return true;
  }
  const written = savedProperties(direct, n, table, "w:tblPr", next, ids, stamp);
  if (!written.ok) return false;
  out.push(written.splice);
  if (!direct) rowsChanged(n, table, out, ids, stamp);
  return true;
}
