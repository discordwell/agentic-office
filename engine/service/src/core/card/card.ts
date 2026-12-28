// The change card: computed from the base and the draft, never from the claim. It counts the turn's tracked
// changes, the blocks and sections they touch, the words they insert and delete, the table rows and columns added
// and deleted (rows.ts), the numbers, dates and amounts that changed, the links, controls and definitions written
// untracked in tracked mode, what the ledger says did not land, and what Word draws wrong that the turn made (drawn/).
import type { ChangeCard, DocState, NotDone, TurnLedger } from "@agentic-office/contracts";
import type { AnchorId, ChangeMode, StoryScope } from "@agentic-office/types";
import {
  byAnchor,
  differences,
  formattedBlocks,
  keyedStories,
  kindOnly,
  NOT_CHECKED,
} from "../checks/index.ts";
import { constructCounts, wrappersWritten } from "../checks/constructs.ts";
import { commentFacts } from "../comments/threads.ts";
import { drawnIn, drawnSince } from "../drawn/index.ts";
import { words } from "../ops/words.ts";
import { viewOf } from "../projection/view.ts";
import { paneCount } from "../revisions/registry/index.ts";
import { definitionsAdded } from "./definitions.ts";
import { figuresOf } from "./figures.ts";
import { rowAndColumnCounts } from "./rows.ts";
import { stylesChanged } from "./styles.ts";

const STRUCTURE = new Set(["table", "row", "cell"]);

/** The words a change from one text to another deletes and inserts, by a word-level diff. */
export function wordCounts(
  before: string,
  after: string,
): { readonly deleted: number; readonly inserted: number } {
  const [deleted, inserted] = wordDiff(words(before), words(after));
  return { deleted, inserted };
}

/** The lengths of the longest common subsequence's complement on each side: [deleted, inserted]. */
function wordDiff(was: readonly string[], now: readonly string[]): [number, number] {
  let from = 0;
  while (from < was.length && from < now.length && was[from] === now[from]) from++;
  let back = 0;
  while (back < was.length - from && back < now.length - from && was.at(-1 - back) === now.at(-1 - back)) back++;
  const [before, after] = [was, now].map((x) => x.slice(from, x.length - back)) as [string[], string[]];
  const n = before.length;
  const m = after.length;
  let prev = Array.from({ length: m + 1 }, () => 0);
  for (let i = 1; i <= n; i++) {
    const row = Array.from({ length: m + 1 }, () => 0);
    for (let j = 1; j <= m; j++)
      row[j] =
        before[i - 1] === after[j - 1]
          ? (prev[j - 1] ?? 0) + 1
          : Math.max(prev[j] ?? 0, row[j - 1] ?? 0);
    prev = row;
  }
  const common = prev[m] ?? 0;
  return [n - common, m - common];
}

function notDone(ledger: TurnLedger): NotDone[] {
  return [
    ...ledger.openRefusals.map((refusal): NotDone => ({ kind: "refused", refusal })),
    ...ledger.displaced.map((op): NotDone => ({ kind: "displaced", op })),
    ...ledger.unknownCalls.map((call): NotDone => ({ kind: "unknown", call })),
  ];
}

/** New threads, new replies and threads newly marked done, from the drafts' comments. */
function commentCounts(base: DocState, draft: DocState): ChangeCard["comments"] {
  const b = commentFacts(base) ?? new Map();
  const d = commentFacts(draft) ?? new Map();
  let added = 0;
  let replies = 0;
  const resolved = new Set<string>();
  for (const [id, now] of d) {
    const was = b.get(id);
    if (was === undefined) {
      if (now.replyTo === null) added++;
      else replies++;
    } else if (now.resolved && !was.resolved && now.replyTo === null) resolved.add(id);
  }
  return { added, replies, resolved: resolved.size };
}

/** `engine`: blocks whose only write is the engine's own keep, which the card counts as no change (formattedBlocks). */
export function buildChangeCard(
  base: DocState,
  draft: DocState,
  name: string,
  ledger: TurnLedger,
  decided: number,
  mode: ChangeMode,
  engine: ReadonlySet<AnchorId> = new Set(),
): ChangeCard {
  const [b, d] = keyedStories(base, draft) ?? [[], []];
  // A table, a row or a cell shows no text of its own: rowAndColumnCounts counts them.
  const diffs = differences(byAnchor(b), byAnchor(d)).filter((x) => {
    const shown = x.after ?? x.before;
    return shown?.scope !== "cmt" && !STRUCTURE.has(shown?.kind ?? "paragraph") && !kindOnly(x);
  });
  let inserted = 0;
  let deleted = 0;
  const sections = new Set<string>();
  const parts = new Set<StoryScope>();
  const figures: ChangeCard["figures"][number][] = [];
  for (const x of diffs) {
    const before = x.before?.text ?? "";
    const after = x.after?.text ?? "";
    const w = wordCounts(before, after);
    deleted += w.deleted;
    inserted += w.inserted;
    const shown = x.after ?? x.before;
    const under = shown?.place.under;
    if (under !== null && under !== undefined) sections.add(under);
    const scope = shown?.scope;
    if (scope !== undefined && /^(hdr|ftr)\d+$/u.test(scope)) parts.add(scope);
    figures.push(...figuresOf(x.anchor, before, after));
  }
  const styles = stylesChanged(base, draft);
  const all = drawnIn(draft);
  const drawn = drawnSince(base, draft, all);
  const drawnNow = all.flatMap((d) => (d.hair === true ? [] : [{ anchor: d.anchor, place: d.place, text: d.text }]));
  return {
    doc: name,
    tracked: paneCount(base.doc, draft.doc),
    decided,
    blocks: diffs.length,
    formatted: formattedBlocks(base, draft, engine)?.length ?? 0,
    sections: [...sections],
    words: { inserted, deleted },
    ...rowAndColumnCounts(base, draft),
    comments: commentCounts(base, draft),
    constructs: constructCounts(base, draft),
    notTracked:
      mode === "tracked" ? [...wrappersWritten(base, draft), ...definitionsAdded(base, draft)] : [],
    figures,
    notDone: notDone(ledger),
    notChecked: NOT_CHECKED.map((n) => n.what),
    ...(styles.length === 0 ? {} : { styles }),
    ...(parts.size === 0 ? {} : { headersFooters: placesOfParts(draft, [...parts]) }),
    ...(drawn.length === 0 ? {} : { drawn }),
    ...(drawnNow.length === 0 ? {} : { drawnNow }),
  };
}

/** Each changed header or footer with where it shows, in the draft's story order. */
function placesOfParts(
  draft: DocState,
  scopes: readonly StoryScope[],
): NonNullable<ChangeCard["headersFooters"]> {
  return viewOf(draft.doc).stories.flatMap((s) =>
    scopes.includes(s.scope) ? [{ scope: s.scope, shows: s.shows ?? [] }] : [],
  );
}
