// The merges a write undoes: a value given to a cell of a merge past its first has no place in the file while the merge
// stands, so the merge goes, as Excel's Unmerge Cells takes it off, and each cell keeps its look. A mergeCells left with
// no mergeCell goes too, since it needs one (ECMA-376 Part 1, 18.3.1.55).
import { formatA1, type RangeAt } from "@agentic-office/types";
import { attrAt, attrSplice, childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import type { XmlSplice, XmlTokens } from "../xml/index.ts";
import type { RuleGrowth } from "./fill-rules.ts";

export const undoing = (merges: Iterable<RangeAt>): RuleGrowth[] =>
  [...merges].map((m) => ({ sheet: m.sheet, kind: "merge", from: [m], to: [] }));

/** The sheet part's splices that take the merges `gone` off it. */
export function mergeSplices(t: XmlTokens, gone: readonly RangeAt[]): XmlSplice[] {
  const list = childNamed(t, t.root, "mergeCells");
  if (list === undefined || gone.length === 0) return [];
  const refs = new Set(gone.map((m) => formatA1(m, null)));
  const all = childrenNamed(t, list, "mergeCell");
  const off = all.filter((el) => refs.has((attrAt(t, el, "ref")?.value ?? "").replaceAll("$", "")));
  if (off.length === 0) return [];
  if (off.length === all.length) return [removal(t, list)];
  const count = attrAt(t, list, "count");
  return [
    ...(count === null ? [] : [attrSplice(t, list, "count", String(all.length - off.length))]),
    ...off.map((el) => removal(t, el)),
  ];
}
