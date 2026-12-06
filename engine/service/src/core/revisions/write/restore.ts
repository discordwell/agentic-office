// The review's later passes, one properties element each: a rejected property change gives its element back the
// properties it recorded, keeping what is not a property (a paragraph's mark revisions and section, a row's own
// insertion, a section's header references); a cell merge sets the cell's vertical merge to what it records.
import type { Named } from "../../wml/index.ts";
import { attr, children } from "../../wml/index.ts";
import {
  elementRange,
  escapeAttribute,
  prefixOf,
  resolvePrefix,
  tagName,
  TOKEN,
  type XmlSplice,
} from "../../xml/index.ts";
import type { ReviewChoice } from "./decide.ts";

/** What each properties element keeps when a change is rejected, and whether it goes before the recorded ones. */
const KEPT: Readonly<
  Record<string, { readonly names: readonly string[]; readonly first: boolean }>
> = {
  "w:rPr": { names: ["w:ins", "w:del", "w:moveFrom", "w:moveTo"], first: true },
  "w:pPr": { names: ["w:rPr", "w:sectPr"], first: false },
  "w:trPr": { names: ["w:ins", "w:del"], first: false },
  "w:tcPr": { names: ["w:cellIns", "w:cellDel", "w:cellMerge"], first: false },
  "w:sectPr": { names: ["w:headerReference", "w:footerReference"], first: true },
};

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The element with this name and w:id, or -1. */
export function findElement(n: Named, name: string, id: string): number {
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === name && n.t.kind[i] !== TOKEN.end && attr(n, i, "w", "id") === id) return i;
  return -1;
}

/** The content of a properties element, between its tags; "" for an empty element. */
function inner(n: Named, el: number | undefined): string {
  if (el === undefined || n.t.kind[el] === TOKEN.empty) return "";
  return n.t.source.slice(n.t.start[el + 1] ?? 0, n.t.start[n.t.pair[el] ?? el] ?? 0);
}

/** The splice that rejects a property change: its properties element holds the recorded properties again. */
function rejectChange(n: Named, change: number): XmlSplice {
  const props = n.t.parent[change] ?? -1;
  const recorded = inner(n, children(n, change)[0]);
  const kept = KEPT[n.name[props] ?? ""];
  const keep =
    kept === undefined
      ? ""
      : children(n, props)
          .filter((c) => kept.names.includes(n.name[c] ?? ""))
          .map((c) => source(n, c))
          .join("");
  return {
    from: n.t.start[props + 1] ?? 0,
    to: n.t.start[n.t.pair[props] ?? props] ?? 0,
    text: kept?.first === true ? keep + recorded : recorded + keep,
  };
}

const CT_ORDER_BEFORE_VMERGE = new Set(["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge"]);

/** The cell's w:vMerge as the merge records it: rest restarts a merge, cont continues one, none ends it. */
function cellMerge(n: Named, merge: number, choice: ReviewChoice): XmlSplice {
  const t = n.t;
  const tcPr = t.parent[merge] ?? -1;
  const value = attr(n, merge, "w", choice === "accept" ? "vMerge" : "vMergeOrig");
  const prefix = prefixOf(tagName(t, merge));
  const el = (local: string): string => (prefix === "" ? local : `${prefix}:${local}`);
  const declared =
    prefix === "" ? ` xmlns:wr="${escapeAttribute(resolvePrefix(t, merge, "") ?? "", '"')}"` : "";
  const val = prefix === "" ? "wr:val" : `${prefix}:val`;
  const vMerge =
    value === "rest"
      ? `<${el("vMerge")}${declared} ${val}="restart"/>`
      : value === "cont"
        ? `<${el("vMerge")}/>`
        : "";
  const kids = children(n, tcPr).filter((c) => c !== merge && n.name[c] !== "w:vMerge");
  const before = kids.filter((c) => CT_ORDER_BEFORE_VMERGE.has(n.name[c] ?? ""));
  const after = kids.filter((c) => !CT_ORDER_BEFORE_VMERGE.has(n.name[c] ?? ""));
  return {
    from: t.start[tcPr + 1] ?? 0,
    to: t.start[t.pair[tcPr] ?? tcPr] ?? 0,
    text: [...before.map((c) => source(n, c)), vMerge, ...after.map((c) => source(n, c))].join(""),
  };
}

/** Properties elements that may be left out: one that a rejection leaves empty goes whole. */
const OPTIONAL = new Set(["w:rPr", "w:pPr", "w:trPr", "w:tcPr", "w:tblPrEx"]);

/** The splice of one later pass, or null when the element is gone (an earlier decision took it). */
export function rewriteSplice(
  n: Named,
  name: string,
  id: string,
  choice: ReviewChoice,
): XmlSplice | null {
  const el = findElement(n, name, id);
  if (el < 0) return null;
  const props = n.t.parent[el] ?? -1;
  if (n.t.kind[props] !== TOKEN.start) return null;
  const splice = name === "w:cellMerge" ? cellMerge(n, el, choice) : rejectChange(n, el);
  return splice.text === "" && OPTIONAL.has(n.name[props] ?? "")
    ? { ...elementRange(n.t, props), text: "" }
    : splice;
}
