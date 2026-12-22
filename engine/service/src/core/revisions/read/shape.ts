// Reading every revision kind (ECMA-376 17.13.5) and judging its shape. A shape the core cannot edit around is
// recorded as a typed problem, never thrown: the projection still shows the block, and a write in that block is
// refused with unsafe_revision_shape.
import { attr, children, type Named } from "../../wml/names.ts";
import type { Revision, ShapeProblem } from "../../wml/model.ts";
import { changeHead } from "./halves.ts";

export const RUN_REVISIONS: ReadonlyMap<string, Revision["kind"]> = new Map([
  ["w:ins", "ins"],
  ["w:del", "del"],
  ["w:moveFrom", "moveFrom"],
  ["w:moveTo", "moveTo"],
]);

/** Revisions of table structure: a row's in trPr, a cell's in tcPr. A cell merge changes cell properties. */
export const ROW_REVISIONS: ReadonlyMap<string, Revision["kind"]> = new Map([
  ["w:ins", "ins"],
  ["w:del", "del"],
]);
export const CELL_REVISIONS: ReadonlyMap<string, Revision["kind"]> = new Map([
  ["w:cellIns", "ins"],
  ["w:cellDel", "del"],
  ["w:cellMerge", "format"],
]);

/**
 * The change of these kinds that a properties element marks, or null. A row that one author put in and another struck
 * has both marks, and is gone as a word struck in an insertion is.
 */
export function readMark(
  n: Named,
  pr: number,
  kinds: ReadonlyMap<string, Revision["kind"]>,
): Revision | null {
  if (pr < 0) return null;
  const marks = children(n, pr).flatMap((c) => {
    const kind = kinds.get(n.name[c] ?? "");
    return kind === undefined ? [] : [readRevision(n, c, kind)];
  });
  return marks.find((m) => m.kind === "del") ?? marks[0] ?? null;
}

/** How deep run-level revisions may nest: a deletion of another author's insertion is two. */
export const MAX_REVISION_DEPTH = 2;

export function readRevision(n: Named, at: number, kind: Revision["kind"]): Revision {
  const head = changeHead(n, at);
  return {
    kind,
    id: attr(n, at, "w", "id") ?? "",
    change: attr(n, head, "w", "id") ?? "",
    author: attr(n, at, "w", "author") ?? null,
    date: attr(n, at, "w", "date") ?? null,
    at,
  };
}

/** True when the text it holds is removed in the accepted view. */
export function removes(revs: readonly Revision[]): boolean {
  return revs.some((r) => r.kind === "del" || r.kind === "moveFrom");
}

function attributeProblems(r: Revision): ShapeProblem[] {
  const out: ShapeProblem[] = [];
  if (r.author === null || r.author.trim() === "")
    out.push({
      shape: "revision_without_author",
      at: r.at,
      detail: `a w:${r.kind} with no author`,
    });
  if (!/^-?\d+$/.test(r.id.trim()))
    out.push({
      shape: "malformed_markup",
      at: r.at,
      detail: `a w:${r.kind} whose w:id is ${r.id === "" ? "missing" : JSON.stringify(r.id)}`,
    });
  return out;
}

function nestingProblem(outer: readonly Revision[], r: Revision): ShapeProblem | null {
  if (outer.length >= MAX_REVISION_DEPTH)
    return {
      shape: "nested_too_deep",
      at: r.at,
      detail: `a w:${r.kind} nested ${outer.length + 1} revisions deep`,
    };
  const parent = outer.at(-1);
  if (parent === undefined) return null;
  // The one nesting Word writes is a deletion inside an insertion or a move's new place: words deleted after they
  // were typed or moved there.
  if ((parent.kind === "ins" || parent.kind === "moveTo") && r.kind === "del") return null;
  return {
    shape: "malformed_markup",
    at: r.at,
    detail: `a w:${r.kind} inside a w:${parent.kind}`,
  };
}

/** The problems of entering revision r inside the revisions `outer`. */
export function enterProblems(outer: readonly Revision[], r: Revision): ShapeProblem[] {
  const nested = nestingProblem(outer, r);
  return nested === null ? attributeProblems(r) : [...attributeProblems(r), nested];
}

/** A text element out of place: deleted text outside a deletion, or live text inside one. */
export function textProblem(
  name: string,
  revs: readonly Revision[],
  at: number,
): ShapeProblem | null {
  // Moved-from text stays w:t (ECMA-376 17.13.5.22); only a deletion holds deleted text.
  const deleted = revs.some((r) => r.kind === "del");
  if ((name === "w:delText" || name === "w:delInstrText") && !deleted)
    return { shape: "malformed_markup", at, detail: `a ${name} outside a deletion` };
  if ((name === "w:t" || name === "w:instrText") && deleted)
    return { shape: "malformed_markup", at, detail: `a ${name} inside a deletion` };
  return null;
}

/** The problems of a paragraph mark's or a format change's own attributes. */
export function markProblems(r: Revision): ShapeProblem[] {
  return attributeProblems(r);
}
