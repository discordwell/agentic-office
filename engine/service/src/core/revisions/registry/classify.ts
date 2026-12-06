// Every revision element of ECMA-376 17.13.5, classified by its name and where it sits. An element in a place the
// standard gives it none is misplaced (an unattached w:numberingChange), and no decision touches it.
import type { RevisionKind } from "@agentic-office/contracts";
import type { Named } from "../../wml/index.ts";

export const RUN_LEVEL: ReadonlySet<string> = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);
export const REMOVING: ReadonlySet<string> = new Set(["w:del", "w:moveFrom"]);
export const MOVES: ReadonlySet<string> = new Set(["w:moveFrom", "w:moveTo"]);

/** Property-change elements, each with the properties element it must sit in and its kind. */
const PROPERTY_CHANGES: ReadonlyMap<string, readonly [string, RevisionKind]> = new Map([
  ["w:pPrChange", ["w:pPr", "paragraph_format"]],
  ["w:tblPrChange", ["w:tblPr", "table_format"]],
  ["w:tblPrExChange", ["w:tblPrEx", "row_format"]],
  ["w:trPrChange", ["w:trPr", "row_format"]],
  ["w:tcPrChange", ["w:tcPr", "cell_format"]],
  ["w:tblGridChange", ["w:tblGrid", "grid_format"]],
  ["w:sectPrChange", ["w:sectPr", "section_format"]],
  ["w:numberingChange", ["w:numPr", "numbering"]],
]);
const CELL_MARKS: ReadonlyMap<string, RevisionKind> = new Map([
  ["w:cellIns", "cell_insertion"],
  ["w:cellDel", "cell_deletion"],
  ["w:cellMerge", "cell_merge"],
]);

/** Elements that are revisions: every one carries a w:id, and all but w:tblGridChange an author. */
export const REVISION_ELEMENTS: ReadonlySet<string> = new Set([
  ...RUN_LEVEL,
  "w:rPrChange",
  ...PROPERTY_CHANGES.keys(),
  ...CELL_MARKS.keys(),
]);

/** Elements whose schema has no w:author (CT_TblGridChange is a CT_Markup). */
export const AUTHORLESS: ReadonlySet<string> = new Set(["w:tblGridChange"]);

export const MOVE_RANGES: ReadonlyMap<string, readonly ["from" | "to", "start" | "end"]> = new Map([
  ["w:moveFromRangeStart", ["from", "start"]],
  ["w:moveFromRangeEnd", ["from", "end"]],
  ["w:moveToRangeStart", ["to", "start"]],
  ["w:moveToRangeEnd", ["to", "end"]],
]);
export const CUSTOM_XML_MOVE_RANGES: ReadonlySet<string> = new Set([
  "w:customXmlMoveFromRangeStart",
  "w:customXmlMoveFromRangeEnd",
  "w:customXmlMoveToRangeStart",
  "w:customXmlMoveToRangeEnd",
]);

export type Placement =
  | { readonly k: "run" }
  | { readonly k: "mark" }
  | { readonly k: "property"; readonly kind: RevisionKind }
  | { readonly k: "misplaced"; readonly detail: string };

const RUN_LEVEL_KIND: Readonly<Record<string, RevisionKind>> = {
  "w:ins": "insertion",
  "w:del": "deletion",
  "w:moveFrom": "move",
  "w:moveTo": "move",
};
const MARK_KIND: Readonly<Record<string, RevisionKind>> = {
  "w:ins": "para_mark_insertion",
  "w:del": "para_mark_deletion",
  "w:moveFrom": "move",
  "w:moveTo": "move",
};

const parentName = (n: Named, el: number, up = 1): string => {
  let at = el;
  for (let k = 0; k < up; k++) at = n.t.parent[at] ?? -1;
  return n.name[at] ?? "";
};

function runLevelPlacement(n: Named, el: number, name: string): Placement {
  const parent = parentName(n, el);
  if (parent === "w:rPr") {
    if (parentName(n, el, 2) === "w:pPr") return { k: "mark" };
    return { k: "misplaced", detail: `a ${name} in a run's w:rPr` };
  }
  if (parent === "w:trPr" && (name === "w:ins" || name === "w:del")) return { k: "mark" };
  if (parent === "w:numPr")
    return name === "w:ins"
      ? { k: "property", kind: "numbering" }
      : { k: "misplaced", detail: `a ${name} in w:numPr` };
  if (parent.endsWith("Pr") || parent === "w:trPr")
    return { k: "misplaced", detail: `a ${name} in ${parent}` };
  return { k: "run" };
}

/** Where a revision element sits, which decides its kind and how a review decides it. */
export function placementOf(n: Named, el: number): Placement {
  const name = n.name[el] ?? "";
  if (RUN_LEVEL.has(name)) return runLevelPlacement(n, el, name);
  const parent = parentName(n, el);
  if (name === "w:rPrChange")
    return parent === "w:rPr"
      ? { k: "property", kind: "format" }
      : { k: "misplaced", detail: `a w:rPrChange in ${parent}` };
  const cell = CELL_MARKS.get(name);
  if (cell !== undefined)
    return parent === "w:tcPr"
      ? { k: "property", kind: cell }
      : { k: "misplaced", detail: `a ${name} in ${parent}` };
  const prop = PROPERTY_CHANGES.get(name);
  if (prop !== undefined && parent === prop[0]) return { k: "property", kind: prop[1] };
  const what = name === "w:numberingChange" ? "an unattached w:numberingChange" : `a ${name}`;
  return { k: "misplaced", detail: `${what} in ${parent}` };
}

/** The registry's kind of a revision element in its place. */
export function kindOf(n: Named, el: number, p: Placement): RevisionKind {
  const name = n.name[el] ?? "";
  if (p.k === "property") return p.kind;
  if (p.k === "run") return RUN_LEVEL_KIND[name] ?? "insertion";
  if (p.k === "mark")
    return parentName(n, el) === "w:trPr"
      ? name === "w:ins"
        ? "row_insertion"
        : "row_deletion"
      : (MARK_KIND[name] ?? "para_mark_insertion");
  return name === "w:rPrChange" ? "format" : (RUN_LEVEL_KIND[name] ?? "format");
}
