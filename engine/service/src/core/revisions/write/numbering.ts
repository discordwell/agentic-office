// A paragraph's numbering as a tracked change (ECMA-376 17.13.5): numbering a paragraph that had none writes its
// w:numPr with a w:ins, which a rejection removes whole; changing or removing numbering it had is a paragraph property
// change that records the earlier properties (props.ts). doc.format calls this (format.ts).
import type { TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { children } from "../../wml/index.ts";
import { elementRange, TOKEN, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { changeProperties, ownInserted, PROPERTIES, type PropertyWrite } from "./props.ts";
import { wAt } from "./xml.ts";

/** CT_PPrBase's elements before w:numPr. */
const BEFORE_NUMPR = new Set([
  "w:pStyle",
  "w:keepNext",
  "w:keepLines",
  "w:pageBreakBefore",
  "w:framePr",
  "w:widowControl",
]);

export interface NumberingRef {
  readonly numId: number;
  readonly ilvl: number;
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Paragraph `p` numbered by `num`, or its numbering removed (null), as a tracked change. */
export function numberingChange(
  n: Named,
  p: number,
  num: NumberingRef | null,
  ids: RevisionIds,
  stamp: TurnStamp,
): PropertyWrite {
  const w = wAt(n.t, p);
  const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
  const props = pPr === undefined ? [] : children(n, pPr);
  const had = props.find((c) => n.name[c] === "w:numPr");
  const numPr = (mark: string): string =>
    num === null
      ? ""
      : `<${w.el("numPr")}><${w.el("ilvl")} ${w.el("val")}="${num.ilvl}"/><${w.el("numId")} ${w.el("val")}="${num.numId}"/>${mark}</${w.el("numPr")}>`;
  if (had === undefined && num !== null) {
    // An own new paragraph takes its numbering untracked, as its other properties (ownInserted).
    const fresh = numPr(
      ownInserted(n, p, stamp) ? "" : `<${w.el("ins")}${w.revision(ids.next(), stamp)}/>`,
    );
    if (pPr === undefined || n.t.kind[pPr] === TOKEN.empty) {
      const r =
        pPr === undefined
          ? { from: n.t.start[p + 1] ?? 0, to: n.t.start[p + 1] ?? 0 }
          : elementRange(n.t, pPr);
      return { ok: true, splice: { ...r, text: `<${w.el("pPr")}>${fresh}</${w.el("pPr")}>` } };
    }
    const after = props.filter((c) => BEFORE_NUMPR.has(n.name[c] ?? "")).at(-1);
    const at = after === undefined ? (n.t.start[pPr + 1] ?? 0) : elementRange(n.t, after).to;
    const splice: XmlSplice = { from: at, to: at, text: fresh };
    return { ok: true, splice };
  }
  const kept = PROPERTIES["w:pPr"].kept as readonly string[];
  const next = props
    .filter((c) => !kept.includes(n.name[c] ?? "") && n.name[c] !== "w:pPrChange")
    .map((c) => (c === had ? numPr("") : source(n, c)))
    .join("");
  return changeProperties(n, p, "w:pPr", next, ids, stamp);
}
