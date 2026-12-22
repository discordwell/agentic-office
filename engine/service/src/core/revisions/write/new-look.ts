// The run properties new text in a paragraph takes (paragraph.ts): the run it replaces or follows, else the
// paragraph mark's.
import { child, children, type Named } from "../../wml/index.ts";
import { elementRange } from "../../xml/index.ts";
import { NOT_COPIED_LOOK } from "./format.ts";

/**
 * A run's properties as markup, for new text that copies them; without its pending format change, unless `kept` says of
 * that change's element that it is on the new text too.
 */
export function copiedRunProps(
  n: Named,
  run: number | undefined,
  kept: (change: number) => boolean = () => false,
): string {
  if (run === undefined) return "";
  const rPr = child(n, run, "w:rPr");
  if (rPr < 0) return "";
  const range = elementRange(n.t, rPr);
  const change = child(n, rPr, "w:rPrChange");
  if (change < 0 || kept(change)) return n.t.source.slice(range.from, range.to);
  const cut = elementRange(n.t, change);
  return n.t.source.slice(range.from, cut.from) + n.t.source.slice(cut.to, range.to);
}

const MARK_RECORDS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);

/**
 * The look of new text in a paragraph that shows none, such as an empty cell: its mark's run properties, as Word types
 * there, less the marks a line writes.
 */
export function markItems(n: Named, p: number): { readonly name: string; readonly xml: string }[] {
  const pPr = child(n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  return (rPr < 0 ? [] : children(n, rPr))
    .filter((c) => !MARK_RECORDS.has(n.name[c] ?? "") && !NOT_COPIED_LOOK.has(n.name[c] ?? ""))
    .map((c) => {
      const r = elementRange(n.t, c);
      return { name: n.name[c] ?? "", xml: n.t.source.slice(r.from, r.to) };
    });
}
