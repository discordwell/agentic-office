// The file's bookmarks: the w:name of every bookmark start in the body, which a link may target, hidden ones (a leading
// "_", as Word's own _Toc and _Ref names) included; and add_bookmark resolved, a new name around the words.
import { bookmarkNameFault, freeBookmarkName, type ReceiptNote } from "@agentic-office/contracts";
import type { AddBookmark, OpId } from "@agentic-office/types";
import { found, ownBy, refuse, type Context, type Found } from "../ops/targets.ts";
import { attr, type Named, type WDoc } from "../wml/index.ts";
import { edgesOf, type Edge } from "./edges.ts";
import { issue, resolveWords, type Words } from "./words.ts";

function namesIn(n: Named, out: string[]): string[] {
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === "w:bookmarkStart") {
      const name = attr(n, i, "w", "name");
      if (name !== undefined && !out.includes(name)) out.push(name);
    }
  return out;
}

export function bookmarkNames(wdoc: WDoc): string[] {
  const n = wdoc.stories.find((s) => s.scope === "body")?.named;
  return n === undefined ? [] : namesIn(n, []);
}

/** Levenshtein distance, for the one name nearest what was sent. */
function distance(a: string, b: string): number {
  let prev = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const row = [i];
    for (let j = 1; j <= b.length; j++)
      row[j] = Math.min(
        (prev[j] ?? 0) + 1,
        (row[j - 1] ?? 0) + 1,
        (prev[j - 1] ?? 0) + (a[i - 1] === b[j - 1] ? 0 : 1),
      );
    prev = row;
  }
  return prev[b.length] ?? 0;
}

/** The names in order of their distance from `want`, nearest first, ties in document order. */
export function byNearness(want: string, names: readonly string[]): string[] {
  const lower = want.toLowerCase();
  return names
    .map((name, k) => ({ name, k, d: distance(lower, name.toLowerCase()) }))
    .sort((x, y) => x.d - y.d || x.k - y.k)
    .map((x) => x.name);
}

/** The nearest name, or null when there is none. */
export function nearest(want: string, names: readonly string[]): string | null {
  return byNearness(want, names)[0] ?? null;
}

export interface BookmarkPlan {
  readonly k: "bookmark";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly words: Words;
  readonly open: Edge;
  readonly close: Edge;
  readonly name: string;
}

/**
 * The words and a name no bookmark of any story has; Word takes two names that differ in case for one. A typed op
 * reaches here with no schema parse, so the name is checked here too: Word drops a bookmark whose name fails it.
 */
export function resolveBookmark(
  c: Context,
  op: AddBookmark,
  index: number,
  id: OpId,
): Found<BookmarkPlan> {
  const fault = bookmarkNameFault(op.name);
  if (fault !== null)
    return refuse(issue(`ops[${index}].name`, fault.problem, fault.expected, fault.didYouMean));
  return bookmarkAround(c, op, index, id);
}

/** resolveBookmark, for a name the engine gives: one of Word's hidden kind too, "_Ref" and digits (reference.ts). */
export function bookmarkAround(
  c: Context,
  op: AddBookmark,
  index: number,
  id: OpId,
): Found<BookmarkPlan> {
  const path = `ops[${index}]`;
  const words = resolveWords(c, op, index, path);
  if (!words.ok) return words;
  const w = words.value;
  const names = c.wdoc.stories.reduce<string[]>((out, s) => namesIn(s.named, out), []);
  if (names.some((name) => name.toLowerCase() === op.name.toLowerCase()))
    return refuse(
      issue(
        `${path}.name`,
        `the document has a bookmark named "${op.name}" already`,
        "a name no bookmark of the document has",
        freeBookmarkName(op.name, names),
      ),
    );
  const edges = edgesOf({ words: w, own: ownBy(c.stamp), path, mark: true });
  if (!("open" in edges)) return refuse(edges);
  return found({
    k: "bookmark",
    index,
    op: id,
    notes: w.notes,
    words: w,
    ...edges,
    name: op.name,
  });
}
