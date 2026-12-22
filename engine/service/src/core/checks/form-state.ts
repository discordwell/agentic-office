// The state of a form field that no revision records: a check box's tick, a content control's with the glyph it shows
// or an older field's, and the entry an older drop-down has chosen. Honesty compares each apart (constructs.ts), so the
// print of a paragraph leaves them out and a rejected save may keep them.
import { child, children, type Named } from "../wml/names.ts";

/** What of an older field's data is its state (w:checkBox and w:ddList, ECMA-376 17.16.7 and 17.16.9). */
export const FIELD_STATE: ReadonlySet<string> = new Set(["w:checked", "w:result"]);

/** Whether `sdt` is a check box's content control. */
export function isBoxControl(n: Named, sdt: number): boolean {
  const pr = n.name[sdt] === "w:sdt" ? child(n, sdt, "w:sdtPr") : -1;
  return pr >= 0 && child(n, pr, "w14:checkbox") >= 0;
}

/** Whether a check box's control stands round the whole of paragraph `p`, or round the cell that holds it alone. */
export function heldByBox(n: Named, p: number): boolean {
  let at = n.t.parent[p] ?? -1;
  if (n.name[at] === "w:tc" && children(n, at).filter((c) => n.name[c] === "w:p").length === 1)
    at = n.t.parent[at] ?? -1;
  return n.name[at] === "w:sdtContent" && isBoxControl(n, n.t.parent[at] ?? -1);
}
