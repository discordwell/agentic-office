// A Word change as a built record says it: the words it replaced and the words now, as the folder's save prints
// a line's edit, and the block now around the change, not its first words, so the record alone backs a reply. Read
// from the base and the draft by word, a word of context kept when one side is empty.
import type { NetChange } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, type BoundStory } from "../../core/anchors/index.ts";
import { byAnchor, shownStories } from "../../core/checks/index.ts";
import { viewOf } from "../../core/projection/index.ts";
import type { WordView } from "./types.ts";

const SIDE = 80;
const AROUND = 8;

const cut = (t: string, n = SIDE): string => (t.length <= n ? t : `${t.slice(0, n - 1)}…`);

/** The changed run of words, before and after, and the words now around it with "…" where the block goes on. */
export function wordChange(
  was: string,
  now: string,
): { readonly what: string; readonly excerpt: string } {
  const a = was.split(/\s+/u).filter((w) => w !== "");
  const b = now.split(/\s+/u).filter((w) => w !== "");
  let p = 0;
  while (p < a.length && p < b.length && a[p] === b[p]) p++;
  let q = 0;
  while (q < a.length - p && q < b.length - p && a[a.length - 1 - q] === b[b.length - 1 - q]) q++;
  // An insert or a delete shows the word beside it, so its side is never empty: "starts" → "starts and copy".
  const lead = (a.length - p - q === 0 || b.length - p - q === 0) && p > 0 ? 1 : 0;
  const tail = lead === 0 && (a.length - p - q === 0 || b.length - p - q === 0) && q > 0 ? 1 : 0;
  const from = a.slice(p - lead, a.length - q + tail).join(" ");
  const to = b.slice(p - lead, b.length - q + tail).join(" ");
  const first = Math.max(0, p - AROUND);
  const last = Math.min(b.length, b.length - q + AROUND);
  const excerpt = `${first > 0 ? "…" : ""}${b.slice(first, last).join(" ")}${last < b.length ? "…" : ""}`;
  return { what: `"${cut(from)}" → "${cut(to)}"`, excerpt: cut(excerpt, 200) };
}

/**
 * The format's net changes with each reworded block's words before and after, and its words now around them; a list
 * item whose words stayed and whose number moved says its number.
 */
export function recordChanges(view: WordView, changes: readonly NetChange[]): NetChange[] {
  const base = byAnchor(shownStories(view.base.doc) ?? []);
  const labels = labelsOf(view);
  return changes.map((c) => {
    const was = base.get(c.anchor as AnchorId)?.text;
    if (c.now === null || was === undefined || was === "") return c;
    if (was !== c.now) return { ...c, ...wordChange(was, c.now) };
    const n = labels.get(c.anchor);
    return n === undefined ? c : { ...c, what: renumberedText(n) };
  });
}

type Labels = { readonly was: string; readonly now: string };
const renumberedText = (n: Labels): string =>
  `the list item now reads "${n.now}" (it read "${n.was}")`;

const labelAt = (s: BoundStory | undefined, i: number): string | null => {
  const body = s?.story.blocks[i]?.body;
  return body?.k === "text" ? (body.list?.label ?? null) : null;
};

/** Each block whose list number differs between the base and the draft, by anchor. */
function labelsOf(view: WordView): Map<string, Labels> {
  const was = bindAnchors(viewOf(view.base.doc.doc), view.base.doc.anchors);
  const now = bindAnchors(viewOf(view.state.doc.doc), view.state.doc.anchors);
  const out = new Map<string, Labels>();
  for (const [anchor, at] of now.at) {
    const before = was.at.get(anchor);
    const a = before === undefined ? null : labelAt(was.stories[before.story], before.block);
    const b = labelAt(now.stories[at.story], at.block);
    if (a !== null && b !== null && a !== b) out.set(anchor, { was: a, now: b });
  }
  return out;
}

/** The record's changes of a Word draft: in the line-marks notation the claim's phrases, with the plain words' change. */
export function wordNetChanges(
  view: WordView,
  plain: readonly NetChange[],
  marked: readonly NetChange[] | null,
): NetChange[] {
  const said = recordChanges(view, plain);
  if (marked === null) return said;
  const by = new Map(said.map((c) => [c.anchor, c]));
  return marked.map((c) => {
    const p = by.get(c.anchor);
    return p?.what === undefined
      ? c
      : { ...c, what: p.what, ...(p.excerpt === undefined ? {} : { excerpt: p.excerpt }) };
  });
}

/**
 * Each list item whose number another change moved and which is no change of its own, as the insert answer's note
 * says it: 'the list item now reads "4." (it read "3.") {anchor}'.
 */
export function renumbered(view: WordView, changed: ReadonlySet<string>): string[] {
  return [...labelsOf(view)]
    .filter(([anchor]) => !changed.has(anchor))
    .map(([anchor, n]) => `${renumberedText(n)} {${anchor}}`);
}
