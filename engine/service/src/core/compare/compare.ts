// compareDocs: the change list between two versions, each read in its accepted view. A version
// whose revision markup the reader refuses gives a refusal, never a list.
import type {
  ChangeList,
  ChangeTotals,
  CompareOutcome,
  CompareRefusal,
  CompareSide,
  DocChange,
  OpenLimits,
  Unwritable,
} from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorMap } from "@agentic-office/types";
import { openPackage } from "../opc/index.ts";
import { viewSteps } from "../projection/view.ts";
import { readSide, type Side } from "./sides.ts";
import { compareStories, type StoryCompare } from "./steps.ts";
import { structureDiffs } from "./structure.ts";
import { classify, type Write } from "./writable.ts";

export interface Compared {
  readonly a: Side;
  readonly b: Side;
  readonly stories: readonly StoryCompare[];
  readonly list: ChangeList;
  /** By story, in step order: what a redline writes. */
  readonly writes: readonly (readonly Write[])[];
}

function totalsOf(changes: readonly DocChange[]): ChangeTotals {
  const count = (kind: DocChange["kind"]): number => changes.filter((c) => c.kind === kind).length;
  return {
    changed: count("changed"),
    rewritten: count("rewritten"),
    inserted: count("inserted"),
    deleted: count("deleted"),
    formatted: count("formatted"),
    wordsInserted: changes.reduce((n, c) => n + c.wordsInserted, 0),
    wordsDeleted: changes.reduce((n, c) => n + c.wordsDeleted, 0),
  };
}

type Outcome =
  | { readonly ok: true; readonly compared: Compared }
  | { readonly ok: false; readonly refusal: CompareRefusal };
interface Kept {
  readonly a: CompareSide["anchors"];
  readonly b: CompareSide["anchors"];
  readonly outcome: Outcome;
}
/** By both versions, the compare of them last asked for: each check of a save asks for the same one. */
const KEPT = new WeakMap<CompareSide["doc"], WeakMap<CompareSide["doc"], Kept>>();

/** The compare with what a redline would write, for redline.ts and the scope check. */
export const compareSides = (before: CompareSide, after: CompareSide): Outcome => atOnce(compareSteps(before, after));

/** As compareSides, in steps. */
export function* compareSteps(before: CompareSide, after: CompareSide): Steps<Outcome> {
  const of = KEPT.get(before.doc) ?? new WeakMap<CompareSide["doc"], Kept>();
  KEPT.set(before.doc, of);
  const had = of.get(after.doc);
  if (had !== undefined && had.a === before.anchors && had.b === after.anchors) return had.outcome;
  const outcome = yield* comparedAnew(before, after);
  of.set(after.doc, { a: before.anchors, b: after.anchors, outcome });
  return outcome;
}

function* comparedAnew(before: CompareSide, after: CompareSide): Steps<Outcome> {
  yield* viewSteps(before.doc);
  const ra = readSide("before", before.doc, before.anchors);
  if (!ra.ok) return ra;
  yield* viewSteps(after.doc);
  const rb = readSide("after", after.doc, after.anchors);
  if (!rb.ok) return rb;
  const [a, b] = [ra.side, rb.side];
  yield;
  const stories = compareStories(a, b);
  yield;
  const classified = stories.map((s) => classify(s, a, b));
  yield;
  const told = stories.flatMap((s) => s.steps.filter((step) => step.change !== null));
  const changes = told.flatMap((step) => step.change ?? []);
  const unwritable: Unwritable[] = [
    ...classified.flatMap((c) => c.unwritable),
    ...structureDiffs(a, b),
  ];
  yield;
  // Two texts that differ are a change.
  const tokenPairs = told.reduce((n, step) => n + (step.k === "pair" ? (step.diff?.tokenPairs ?? 0) : 0), 0);
  const count = (side: Side): number => side.stories.reduce((n, s) => n + s.items.length, 0);
  const list: ChangeList = {
    changes,
    totals: totalsOf(changes),
    unwritable,
    measure: { blocksBefore: count(a), blocksAfter: count(b), tokenPairs },
  };
  return { ok: true, compared: { a, b, stories, list, writes: classified.map((c) => c.writes) } };
}

/** The change list from `a` to `b`, or why there is none. */
export function compareDocs(a: CompareSide, b: CompareSide): CompareOutcome {
  const r = compareSides(a, b);
  return r.ok ? { ok: true, list: r.compared.list } : r;
}

/** A version given as bytes, opened for the compare: its package and its anchors, or the package's refusal. */
export function openSide(
  name: "before" | "after",
  bytes: Uint8Array,
  anchors: AnchorMap | null,
  limits: OpenLimits,
):
  | { readonly ok: true; readonly side: CompareSide }
  | { readonly ok: false; readonly refusal: CompareRefusal } {
  const opened = openPackage(bytes, limits);
  return opened.ok
    ? { ok: true, side: { doc: opened.doc, anchors } }
    : { ok: false, refusal: { code: "package_refused", side: name, refusal: opened.refusal } };
}
