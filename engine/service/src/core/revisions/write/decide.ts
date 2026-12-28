// Accepting or rejecting revision elements inside one part, as splices, in the first of the review's passes: a w:ins or
// w:del around runs keeps its content or goes with it, a move's halves go as one, a paragraph mark's revision is dropped
// or takes its paragraph with it (merges.ts), a row or cell goes or stays, and an accepted property change is dropped.
// A rejected property change and a cell merge rewrite their properties element, each in a later pass (restore.ts).
import type { ReviewDecision } from "@agentic-office/contracts";
import type { Named } from "../../wml/index.ts";
import { attr, child, children, partsOf } from "../../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import type { Found } from "../registry/walk.ts";
import { carriedWith, type MoveHalf } from "./moves.ts";
import { tagsRound, withControl } from "./tables.ts";
import { holder, outermost, type Range } from "./taken.ts";

export type ReviewChoice = ReviewDecision["choice"];

const INSERT_LIKE = new Set(["w:ins", "w:moveTo"]);
const REMOVING = new Set(["w:del", "w:moveFrom"]);
const DELETED_TEXT: Readonly<Record<string, string>> = {
  "w:delText": "t",
  "w:delInstrText": "instrText",
};
const MOVE_RANGE_NAMES = new Set([
  "w:moveFromRangeStart",
  "w:moveFromRangeEnd",
  "w:moveToRangeStart",
  "w:moveToRangeEnd",
]);

export interface Target {
  readonly found: Found;
  readonly choice: ReviewChoice;
}
export interface PartDecision {
  readonly splices: XmlSplice[];
  /** Source ranges removed whole, for the survivors. */
  readonly removed: Range[];
  /** The elements those ranges are of. */
  readonly taken: Set<number>;
  /** Paragraphs (w:p token indexes) whose mark goes: each merges into its neighbour. */
  readonly merges: number[];
  /** Properties to rewrite in later passes: a rejected property change, a cell merge, by element name and w:id. */
  readonly rewrites: {
    readonly name: string;
    readonly id: string;
    readonly choice: ReviewChoice;
  }[];
}

const nothingYet = (): PartDecision => ({
  splices: [],
  removed: [],
  taken: new Set(),
  merges: [],
  rewrites: [],
});

function tokenRange(n: Named, i: number): { from: number; to: number } {
  return { from: n.t.start[i] ?? 0, to: n.t.start[i + 1] ?? 0 };
}

function removalAround(n: Named, i: number): number {
  let a = n.t.parent[i] ?? -1;
  while (a !== -1 && !REMOVING.has(n.name[a] ?? "")) a = n.t.parent[a] ?? -1;
  return a;
}

/** The deleted-text renames that restore a rejected deletion: delText under `el` and under no other removal. */
function restoreText(n: Named, el: number): XmlSplice[] {
  const t = n.t;
  const q = t.source.slice((t.start[el] ?? 0) + 1, t.nameEnd[el] ?? 0);
  const w = q.includes(":") ? (q.split(":")[0] ?? "") : "";
  const out: XmlSplice[] = [];
  for (let i = el + 1; i < (t.pair[el] ?? el); i++) {
    const to = DELETED_TEXT[n.name[i] ?? ""];
    if (to === undefined || (t.kind[i] !== TOKEN.start && t.kind[i] !== TOKEN.empty)) continue;
    if (removalAround(n, i) !== el) continue;
    const name = w === "" ? to : `${w}:${to}`;
    out.push({ from: (t.start[i] ?? 0) + 1, to: t.nameEnd[i] ?? 0, text: name });
    if (t.kind[i] === TOKEN.start) {
      const end = t.pair[i] ?? i;
      out.push({ from: (t.start[end] ?? 0) + 2, to: t.nameEnd[end] ?? 0, text: name });
    }
  }
  return out;
}

const RANGE_MARKERS = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:permStart",
  "w:permEnd",
]);

const NONE: ReadonlySet<number> = new Set();

/**
 * A row, a cell, a table or a decided change of runs goes whole, but the range markers in it whose other end is
 * outside it stay where it was, as Word writes them between rows and cells, so no range is left open (and the
 * file's package check refused the save). `gone`: those an accepted move carries to its new place.
 */
function removeStructure(
  n: Named,
  el: number,
  out: PartDecision,
  gone: ReadonlySet<number> = NONE,
): void {
  const key = (i: number): string =>
    `${(n.name[i] ?? "").replace(/(Start|End)$/u, "")}|${attr(n, i, "w", "id") ?? ""}`;
  const markers: number[] = [];
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++)
    if (RANGE_MARKERS.has(n.name[i] ?? "") && n.t.kind[i] !== TOKEN.end && !gone.has(i))
      markers.push(i);
  const open = markers.filter((m) => markers.filter((o) => key(o) === key(m)).length === 1);
  // A control round it alone goes with it: one without a cell or a row is no part of a table.
  const round = withControl(n, el, "both");
  const range = elementRange(n.t, round);
  const text = open.map((m) =>
    n.t.source.slice(elementRange(n.t, m).from, elementRange(n.t, m).to),
  );
  out.splices.push({ ...range, text: text.join("") }, ...(n.name[round] === "w:sdt" ? tagsRound(n, round) : []).map((c) => ({ ...elementRange(n.t, c), text: "" })));
  out.removed.push(range);
  out.taken.add(el);
}

function unwrap(n: Named, el: number, out: PartDecision): void {
  if (n.t.kind[el] === TOKEN.empty) {
    out.splices.push({ ...elementRange(n.t, el), text: "" });
    return;
  }
  out.splices.push(
    { ...tokenRange(n, el), text: "" },
    { ...tokenRange(n, n.t.pair[el] ?? el), text: "" },
  );
}

/** The marks that say a content control's tags are inserted, within an insertion's words (17.13.5.6, 17.13.5.7). */
const CONTROL_RANGES = new Set(["w:customXmlInsRangeStart", "w:customXmlInsRangeEnd"]);
function dropControlRanges(n: Named, el: number, out: PartDecision): void {
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++)
    if (CONTROL_RANGES.has(n.name[i] ?? "") && n.t.kind[i] !== TOKEN.end)
      out.splices.push({ ...elementRange(n.t, i), text: "" });
}

function decideRunLevel(
  n: Named,
  el: number,
  choice: ReviewChoice,
  out: PartDecision,
  gone: ReadonlySet<number>,
): void {
  const name = n.name[el] ?? "";
  if (INSERT_LIKE.has(name) !== (choice === "accept") || n.t.kind[el] === TOKEN.empty) {
    removeStructure(n, el, out, gone);
    return;
  }
  unwrap(n, el, out);
  if (INSERT_LIKE.has(name)) dropControlRanges(n, el, out);
  if (name === "w:del") out.splices.push(...restoreText(n, el));
}

/** A run-level change rejected: inserted runs go, and deleted ones are shown again. */
export function rejectedChange(n: Named, el: number): XmlSplice[] {
  const out = nothingYet();
  decideRunLevel(n, el, "reject", out, NONE);
  return out.splices;
}

/** When a comment was written, by its w:id; null where the file does not say. */
export type SaidOn = (id: string) => string | null;

/** A row goes whole, and its table with it when no row of the table is left. */
function removeRow(n: Named, tr: number, gone: ReadonlySet<number>, saidOn: SaidOn, out: PartDecision): void {
  const tbl = ancestor(n, tr, "w:tbl");
  const rows = partsOf(n, tbl, "w:tr");
  const el = rows.every((r) => gone.has(r)) ? tbl : tr;
  removeStructure(n, el, out, keptAbove(n, el, gone, saidOn, out));
}

/**
 * A comment that begins above a row that goes and ends in it stays on the words above, as one does whose last line goes:
 * its end and its reference are put behind the last of them. One written when the row was struck already is about its
 * words, though its range reaches a word above so that Word shows it (comments/widen.ts): it goes with the row. Gives
 * the marks that the row does not leave behind.
 */
function keptAbove(n: Named, el: number, gone: ReadonlySet<number>, saidOn: SaidOn, out: PartDecision): ReadonlySet<number> {
  const { t } = n;
  const end = t.pair[el] ?? el;
  const taken = new Set<number>();
  const behind = new Map<number, string>();
  const idOf = (i: number): string => attr(n, i, "w", "id") ?? "";
  const source = (i: number): string => t.source.slice(elementRange(t, i).from, elementRange(t, i).to);
  for (let ref = el + 1; ref < end; ref++) {
    if (n.name[ref] !== "w:commentReference") continue;
    const at = (name: string): number => n.name.findIndex((x, i) => x === name && idOf(i) === idOf(ref));
    const [from, to] = [at("w:commentRangeStart"), at("w:commentRangeEnd")];
    if (from < 0 || from > el || to < el || to > end) continue;
    const struck = child(n, child(n, ancestor(n, ref, "w:tr"), "w:trPr"), "w:del");
    const [said, gave] = [Date.parse(saidOn(idOf(ref)) ?? ""), Date.parse(struck < 0 ? "" : (attr(n, struck, "w", "date") ?? ""))];
    if (said >= gave) continue;
    let last = -1;
    for (let i = from + 1; i < el; i++) if (n.name[i] === "w:p" && t.kind[i] === TOKEN.start && !insideOf(n, i, gone)) last = i;
    if (last < 0) continue;
    behind.set(last, `${behind.get(last) ?? ""}${source(to)}${source(t.parent[ref] ?? ref)}`);
    taken.add(to);
  }
  for (const [p, text] of behind) {
    const at = t.start[t.pair[p] ?? p] ?? 0;
    out.splices.push({ from: at, to: at, text });
  }
  return taken;
}
const insideOf = (n: Named, i: number, some: ReadonlySet<number>): boolean => {
  for (let a = n.t.parent[i] ?? -1; a !== -1; a = n.t.parent[a] ?? -1) if (some.has(a)) return true;
  return false;
};

const ancestor = (n: Named, el: number, name: string): number => {
  for (let a = n.t.parent[el] ?? -1; a !== -1; a = n.t.parent[a] ?? -1)
    if (n.name[a] === name) return a;
  return -1;
};

/** Rows and cells a decision removes: a rejected insertion, an accepted deletion. */
function structureGone(
  n: Named,
  targets: readonly Target[],
): { rows: Set<number>; cells: Set<number> } {
  const rows = new Set<number>();
  const cells = new Set<number>();
  for (const { found: f, choice } of targets) {
    const goes =
      (f.kind.endsWith("insertion") && choice === "reject") ||
      (f.kind.endsWith("deletion") && choice === "accept");
    if (!goes) continue;
    if (f.kind === "row_insertion" || f.kind === "row_deletion")
      rows.add(ancestor(n, f.el, "w:tr"));
    if (f.kind === "cell_insertion" || f.kind === "cell_deletion")
      cells.add(ancestor(n, f.el, "w:tc"));
  }
  for (const tc of cells) {
    const tr = ancestor(n, tc, "w:tr");
    if (partsOf(n, tr, "w:tc").every((c) => cells.has(c))) rows.add(tr);
  }
  return { rows, cells };
}

/** The props element of a dropped mark, dropped too when nothing else is left in it (and its pPr likewise). */
function dropMarks(
  n: Named,
  byProps: ReadonlyMap<number, readonly number[]>,
  out: PartDecision,
): void {
  for (const [props, marks] of byProps) {
    const left = children(n, props).filter((c) => !marks.includes(c));
    if (left.length > 0) {
      for (const m of marks) out.splices.push({ ...elementRange(n.t, m), text: "" });
      continue;
    }
    const up = n.t.parent[props] ?? -1;
    const upLeft = n.name[up] === "w:pPr" ? children(n, up).filter((c) => c !== props) : [0];
    out.splices.push({ ...elementRange(n.t, upLeft.length > 0 ? props : up), text: "" });
  }
}

function decideMark(
  n: Named,
  t: Target,
  marks: Map<number, number[]>,
  gone: ReadonlySet<number>,
  out: PartDecision,
): void {
  const el = t.found.el;
  const props = n.t.parent[el] ?? -1;
  const keep = INSERT_LIKE.has(n.name[el] ?? "") === (t.choice === "accept");
  if (n.name[props] === "w:trPr") {
    if (!keep) return;
    marks.set(props, [...(marks.get(props) ?? []), el]);
    return;
  }
  if (keep) marks.set(props, [...(marks.get(props) ?? []), el]);
  else if (!gone.has(ancestor(n, el, "w:tr"))) out.merges.push(ancestor(n, el, "w:p"));
}

function decideProperty(
  n: Named,
  t: Target,
  marks: Map<number, number[]>,
  out: PartDecision,
): void {
  const f = t.found;
  const el = f.el;
  if (f.kind === "cell_insertion" || f.kind === "cell_deletion") {
    const keep = (f.kind === "cell_insertion") === (t.choice === "accept");
    if (keep) marks.set(n.t.parent[el] ?? -1, [...(marks.get(n.t.parent[el] ?? -1) ?? []), el]);
    return;
  }
  if (f.kind === "numbering" && f.name === "w:ins") {
    if (t.choice === "accept") out.splices.push({ ...elementRange(n.t, el), text: "" });
    else {
      // Rejected numbering takes its w:numPr, and the paragraph's w:pPr when nothing else is left in it.
      const numPr = n.t.parent[el] ?? el;
      const pPr = n.t.parent[numPr] ?? -1;
      const alone = children(n, pPr).length === 1 && n.name[pPr] === "w:pPr";
      out.splices.push({ ...elementRange(n.t, alone ? pPr : numPr), text: "" });
    }
    return;
  }
  if (f.name === "w:numberingChange" || (t.choice === "accept" && f.kind !== "cell_merge")) {
    out.splices.push({ ...elementRange(n.t, el), text: "" });
    return;
  }
  out.rewrites.push({ name: f.name, id: attr(n, el, "w", "id") ?? "", choice: t.choice });
}

/** The range markers of the moves decided: both halves' starts by name, and their ends by id. */
function moveMarkers(n: Named, names: ReadonlySet<string>, out: PartDecision): void {
  if (names.size === 0) return;
  const ids = new Set<string>();
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    if (!MOVE_RANGE_NAMES.has(name) || n.t.kind[i] === TOKEN.end) continue;
    const start = name.endsWith("Start");
    const id = `${name.includes("From") ? "f" : "t"}|${attr(n, i, "w", "id") ?? ""}`;
    if (start && names.has(attr(n, i, "w", "name") ?? "")) ids.add(id);
    if (ids.has(id)) out.splices.push({ ...elementRange(n.t, i), text: "" });
  }
}

/** The halves of the move `name` on one side, by paragraph, in order. */
function halves(targets: readonly Target[], name: string, side: string): MoveHalf[] {
  const by = new Map<number, Set<number>>();
  for (const { found: f } of targets)
    if (f.moveName === name && f.name === side && f.placement.k === "run")
      by.set(f.para, (by.get(f.para) ?? new Set()).add(f.el));
  return [...by].sort(([a], [b]) => a - b).map(([p, els]) => ({ p, halves: els }));
}

/** What the accepted moves carry with their words (moves.ts): written at the new place, and gone from the old one. */
function carryMarks(n: Named, targets: readonly Target[], out: PartDecision): Set<number> {
  const accepted = targets.filter((t) => t.choice === "accept");
  const names = new Set(accepted.flatMap((t) => t.found.moveName ?? []));
  const gone = new Set<number>();
  const leaves = new Set(accepted.flatMap(({ found: f }) => (f.placement.k === "mark" && f.name === "w:moveFrom" ? [f.para] : [])));
  for (const name of names) {
    const [from, to] = ["w:moveFrom", "w:moveTo"].map((side) => halves(accepted, name, side));
    if (from === undefined || from.length !== to?.length) continue;
    from.forEach((f, k) => {
      const at = to[k] ?? f;
      const c = carriedWith(n, f, at);
      out.splices.push(...c.splices);
      // The paragraph is still the one that Word named, where its new place has no name of its own.
      if (leaves.has(f.p) && /^<[\w:]+>$/u.test(tokenText(n.t, at.p)) && n.t.kind[f.p] !== TOKEN.empty)
        out.splices.push({ from: n.t.start[at.p] ?? 0, to: n.t.start[at.p + 1] ?? 0, text: tokenText(n.t, f.p) });
      for (const el of c.gone) gone.add(el);
    });
  }
  for (const el of gone) out.splices.push({ ...elementRange(n.t, el), text: "" });
  return gone;
}

/** Whether element `i` goes with one taken whole: itself, or one it stands in. */
const within = (n: Named, i: number, taken: ReadonlySet<number>): boolean => {
  for (let a = i; a !== -1; a = n.t.parent[a] ?? -1) if (taken.has(a)) return true;
  return false;
};

/** The first pass of a review of these elements of one part. */
export function decidePart(n: Named, targets: readonly Target[], saidOn: SaidOn): PartDecision {
  const out = nothingYet();
  const marks = new Map<number, number[]>();
  const gone = structureGone(n, targets);
  for (const tr of gone.rows) if (!within(n, tr, out.taken)) removeRow(n, tr, gone.rows, saidOn, out);
  for (const tc of gone.cells) if (!within(n, tc, out.taken)) removeStructure(n, tc, out);
  moveMarkers(
    n,
    new Set(targets.flatMap((t) => (t.found.moveName === null ? [] : [t.found.moveName]))),
    out,
  );
  const carried = carryMarks(n, targets, out);
  const ordered = [...targets].sort((a, b) => a.found.el - b.found.el);
  for (const t of ordered) {
    if (within(n, t.found.el, out.taken)) continue;
    const p = t.found.placement.k;
    if (p === "run") decideRunLevel(n, t.found.el, t.choice, out, carried);
    else if (p === "mark") decideMark(n, t, marks, gone.rows, out);
    else if (p === "property") decideProperty(n, t, marks, out);
  }
  // An insertion left holding nothing, such as one whose words another author deleted and the deletion was accepted,
  // goes with what it held, as Word removes it.
  for (const t of ordered) {
    const up = n.t.parent[t.found.el] ?? -1;
    if (t.found.placement.k !== "run" || n.name[up] !== "w:ins" || within(n, up, out.taken))
      continue;
    if (children(n, up).every((c) => within(n, c, out.taken))) removeStructure(n, up, out);
  }
  dropMarks(n, marks, out);
  const outer = outermost(out.removed);
  const inside = (s: XmlSplice): boolean => {
    const r = holder(outer, s);
    return r !== null && (r.from !== s.from || r.to !== s.to);
  };
  return {
    ...out,
    splices: dedupe(out.splices.filter((s) => !inside(s))),
    merges: out.merges.filter((p) => p >= 0),
  };
}

function dedupe(splices: readonly XmlSplice[]): XmlSplice[] {
  const seen = new Set<string>();
  return splices.filter((s) => {
    const key = `${s.from}:${s.to}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
