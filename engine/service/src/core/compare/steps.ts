// A story's alignment as steps in reading order, each with the change it is: a pair (changed, rewritten, formatted
// or the same), a deletion, or an insertion. A deletion comes before the insertion that takes its place. Tables and
// rows make no change of their own: their cells' paragraphs do, and their structure is listed as unwritable.
import type { ChangeSide, DocChange } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { align, inStep } from "./align.ts";
import { isCopy } from "../wml/index.ts";
import { oneLineage } from "./lineage.ts";
import { canonical, formatOf } from "./format.ts";
import type { Item, Side, SideStory } from "./sides.ts";
import { diffWords, wordCount, type WordDiff } from "./words.ts";

export type Step =
  | {
      readonly k: "pair";
      readonly a: Item;
      readonly b: Item;
      readonly diff: WordDiff | null;
      /** The blocks' formatting differs. */
      readonly formatted: boolean;
      readonly change: DocChange | null;
    }
  | { readonly k: "del"; readonly a: Item; readonly change: DocChange | null }
  | { readonly k: "ins"; readonly b: Item; readonly change: DocChange | null };

export interface StoryCompare {
  readonly scope: StoryScope;
  /** null: that version has no such story. */
  readonly a: SideStory | null;
  readonly b: SideStory | null;
  readonly steps: readonly Step[];
}

const sideOf = (x: Item): ChangeSide => ({
  anchor: x.anchor,
  kind: x.block.kind,
  place: x.block.place,
  text: x.text,
});

/** True for the blocks a change list names: text, objects and section marks, not tables or rows. */
const listed = (x: Item): boolean => x.cls !== "table" && x.cls !== "row";
const words = (x: Item): number => (x.cls === "text" ? wordCount(x.text) : 0);

function whole(kind: "inserted" | "deleted", scope: StoryScope, x: Item): DocChange {
  const text = x.text === "" ? [] : [x.text];
  return {
    kind,
    scope,
    before: kind === "deleted" ? sideOf(x) : null,
    after: kind === "inserted" ? sideOf(x) : null,
    deleted: kind === "deleted" ? text : [],
    inserted: kind === "inserted" ? text : [],
    wordsDeleted: kind === "deleted" ? words(x) : 0,
    wordsInserted: kind === "inserted" ? words(x) : 0,
  };
}

function formatDiffers(sa: SideStory, sb: SideStory, x: Item, y: Item): boolean {
  const [px, py] = [x.block.source, y.block.source];
  if (px.k === "sect" && py.k === "sect")
    return canonical(sa.story.named, px.para.sect) !== canonical(sb.story.named, py.para.sect);
  if (px.k !== "p" || py.k !== "p" || x.cls !== "text") return false;
  // Paragraphs of one markup look alike: a write copied it.
  if (isCopy(px.para, py.para)) return false;
  const same = x.text === y.text;
  return formatOf(sa.story.named, px.para, same) !== formatOf(sb.story.named, py.para, same);
}

function pairStep(scope: StoryScope, sa: SideStory, sb: SideStory, x: Item, y: Item): Step {
  const formatted = listed(x) && formatDiffers(sa, sb, x, y);
  if (x.text === y.text || !listed(x)) {
    const change: DocChange | null = formatted
      ? {
          kind: "formatted",
          scope,
          before: sideOf(x),
          after: sideOf(y),
          deleted: [],
          inserted: [],
          wordsDeleted: 0,
          wordsInserted: 0,
        }
      : null;
    return { k: "pair", a: x, b: y, diff: null, formatted, change };
  }
  const diff = diffWords(x.text, y.text);
  const rewritten =
    diff.rewritten && x.cls === "text" && wordCount(x.text) > 0 && wordCount(y.text) > 0;
  const change: DocChange = rewritten
    ? {
        ...whole("deleted", scope, x),
        kind: "rewritten",
        after: sideOf(y),
        inserted: [y.text],
        wordsInserted: words(y),
      }
    : {
        kind: "changed",
        scope,
        before: sideOf(x),
        after: sideOf(y),
        deleted: diff.deleted,
        inserted: diff.inserted,
        wordsDeleted: x.cls === "text" ? diff.wordsDeleted : 0,
        wordsInserted: x.cls === "text" ? diff.wordsInserted : 0,
      };
  // A rewritten block is written new, and the new block's own formatting is checked as an insertion's (writable.ts).
  return { k: "pair", a: x, b: y, diff, formatted: formatted && !rewritten, change };
}

const STILL = new WeakMap<Item, Step>();
/** The step of a block that both versions hold as it was. */
function still(x: Item): Step {
  const step = STILL.get(x) ?? { k: "pair", a: x, b: x, diff: null, formatted: false, change: null };
  STILL.set(x, step);
  return step;
}

/** The steps in reading order of b, each deletion at the place after the last pair before it. */
function ordered(scope: StoryScope, sa: SideStory, sb: SideStory, lineage: boolean): Step[] {
  const [a, b] = [sa.items, sb.items];
  // Where two drafts have as many blocks, each under its anchor, all that is the same in both pairs with itself.
  if (lineage && inStep(a, b)) return b.map((y, i) => (a[i] === y ? still(y) : pairStep(scope, sa, sb, a[i] as Item, y)));
  const pairs = align(a, b, lineage);
  const keyed: {
    readonly slot: number;
    readonly phase: number;
    readonly at: number;
    readonly step: Step;
  }[] = [];
  let slot = 0;
  for (const x of a) {
    const j = pairs.get(x.index);
    if (j !== undefined) {
      slot = j + 1;
      continue;
    }
    keyed.push({
      slot,
      phase: 0,
      at: x.index,
      step: { k: "del", a: x, change: listed(x) ? whole("deleted", scope, x) : null },
    });
  }
  const partner = new Map([...pairs].map(([i, j]) => [j, i]));
  for (const y of b) {
    const i = partner.get(y.index);
    const x = i === undefined ? undefined : a[i];
    const step: Step =
      x === undefined
        ? { k: "ins", b: y, change: listed(y) ? whole("inserted", scope, y) : null }
        : pairStep(scope, sa, sb, x, y);
    keyed.push({ slot: y.index, phase: 1, at: y.index, step });
  }
  keyed.sort((p, q) => p.slot - q.slot || p.phase - q.phase || p.at - q.at);
  return keyed.map((k) => k.step);
}

const EMPTY_ITEMS: readonly Item[] = [];

/**
 * Every story of either version, paired by scope, body first. Versions of one lineage pair a header or footer by its
 * part: a write that gives a section its own renumbers the stories after it (anchors/inherit.ts).
 */
export function compareStories(a: Side, b: Side): StoryCompare[] {
  const lineage = oneLineage(a, b);
  const keyOf = (s: SideStory): string =>
    lineage && /^(hdr|ftr)\d/u.test(s.scope) ? `${s.scope.slice(0, 3)} ${s.story.part}` : s.scope;
  const keys = [...new Set([...a.stories, ...b.stories].map(keyOf))];
  return keys.map((key): StoryCompare => {
    const sa = a.stories.find((s) => keyOf(s) === key) ?? null;
    const sb = b.stories.find((s) => keyOf(s) === key) ?? null;
    const scope = sb?.scope ?? sa?.scope ?? "body";
    if (sa !== null && sb !== null)
      return { scope, a: sa, b: sb, steps: ordered(scope, sa, sb, lineage) };
    const only = (sa ?? sb)?.items ?? EMPTY_ITEMS;
    const steps = only.map((x): Step =>
      sa !== null
        ? { k: "del", a: x, change: listed(x) ? whole("deleted", scope, x) : null }
        : { k: "ins", b: x, change: listed(x) ? whole("inserted", scope, x) : null },
    );
    return { scope, a: sa, b: sb, steps };
  });
}
