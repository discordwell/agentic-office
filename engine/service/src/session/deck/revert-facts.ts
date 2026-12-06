// What a deck revert brought back, read with the diff the card reads (core/card/deck-card.ts): each unit whose words
// came back, both ways in the line notation; each piece back in its box; each unit whose look came back, with its look
// now; each slide back, gone, moved, shown or hidden; and every slide renumbered. Those units are the revert's
// history, so the older-base rule sees what it changed.
import type {
  DeckChangedUnit,
  DeckViewSwitches,
  FontMetricsSource,
} from "@agentic-office/contracts";
import type { AnchorId, OpId } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { deckChanges } from "../../core/card/deck-card.ts";
import { lookNow } from "../../core/card/deck-look.ts";
import { unitsOf } from "../../core/deck-write/lines.ts";
import { labelOf, orderOf } from "./receipt.ts";
import { surfacesOf } from "./surfaces.ts";
import type { BatchFacts, DeckDraft, DeckView } from "./types.ts";
import { Shown } from "./views.ts";

type Slide = BatchFacts["slides"][number];
type Piece = BatchFacts["pieces"][number];
const SLIDE: Readonly<Record<string, Slide["change"]>> = {
  added: "added",
  deleted: "deleted",
  hidden: "hidden",
  shown: "unhidden",
  "given another layout": "relayout",
};

export interface RevertInput {
  readonly view: DeckView;
  readonly after: DeckDraft;
  /** The revert's own op. */
  readonly op: OpId;
  /** The ops it took back. */
  readonly reverting: readonly OpId[];
  readonly switches: DeckViewSwitches;
  readonly fonts: FontMetricsSource;
}

const opsText = (ops: readonly OpId[]): string =>
  ops.length === 1
    ? `op ${ops[0] ?? "?"}`
    : `ops ${ops.slice(0, -1).join(", ")} and ${ops.at(-1) ?? "?"}`;

/** The members of a revert's look line: each unit whose look came back, with its look now. */
function looksBack(
  r: RevertInput,
  anchors: readonly AnchorId[],
  after: Shown,
): BatchFacts["members"] {
  const was = unitsOf(bindDeckAnchors(r.view.state.deck, r.view.state.anchors), anchors);
  const now = unitsOf(bindDeckAnchors(r.after.deck, r.after.anchors), anchors);
  return anchors.flatMap((a) => {
    const u = was.get(a) ?? null;
    const v = now.get(a) ?? null;
    const shown = after.unit(a);
    if (u === null || v === null || shown === null) return [];
    const look = lookNow(r.view.state, u, r.after, v);
    return [{ anchor: a, slide: shown.slide.number, label: labelOf(shown, a), look }];
  });
}

/** A slide the revert put back, took away, moved, showed or hid, with its number both ways. */
function slideRow(
  c: { readonly anchor: AnchorId; readonly what: string },
  op: OpId,
  before: Shown,
  after: Shown,
): Slide | null {
  const moved = /^moved from (\d+) to (\d+)$/u.exec(c.what);
  if (moved !== null)
    return {
      op,
      anchor: c.anchor,
      change: "moved",
      number: { before: Number(moved[1]), after: Number(moved[2]) },
    };
  const change = SLIDE[c.what];
  if (change === undefined) return null;
  const number = {
    before: before.unit(c.anchor)?.slide.number ?? null,
    after: after.unit(c.anchor)?.slide.number ?? null,
  };
  return { op, anchor: c.anchor, change, number };
}

type Change = DeckChangedUnit;

/** A piece the revert put back in its box, with both boxes. */
function pieceRow(c: Extract<Change, { change: "piece" }>, op: OpId, place: string): Piece {
  const same = c.before?.w === c.after?.w && c.before?.h === c.after?.h;
  const still = same && c.before?.x === c.after?.x && c.before?.y === c.after?.y;
  const what = `${place}: ${still ? "column widths" : same ? "moved" : "resized"} back`;
  return { op, anchor: c.anchor, before: c.before, after: c.after, what };
}

/** A unit whose words came back, or that is back or gone, as its line; null for one whose look alone came back. */
function wordsLine(
  c: Change,
  place: string,
  was: string | null,
  now: string | null,
): string | null {
  const at = `{${c.anchor}} ${place}`;
  if (c.change === "inserted") return `${at} back: "${now ?? c.after}"`;
  if (c.change === "deleted") return `${at} gone: "${was ?? c.before}"`;
  if (c.change === "text") return `${at}: "${was ?? c.before}" → "${now ?? c.after}"`;
  // A look change whose marks show in the line is said as its words, as a write's receipt says it.
  return was === now ? null : `${at}: "${was ?? ""}" → "${now ?? ""}"`;
}

export function revertFacts(r: RevertInput): {
  readonly facts: BatchFacts;
  readonly changed: readonly AnchorId[];
} {
  const changes = deckChanges(r.view.state, r.after, r.view.actor);
  const before = new Shown(r.view.state, r.switches, r.fonts);
  const after = new Shown(r.after, r.switches, r.fonts);
  /** "slide 3, left, bullet 2", in the draft that holds it. */
  const placeOf = (a: AnchorId): string => {
    const u = after.unit(a) ?? before.unit(a);
    return u === null ? "no longer in the deck" : `slide ${u.slide.number}, ${labelOf(u, a)}`;
  };
  const said: string[] = [];
  const pieces: Piece[] = [];
  const slides: Slide[] = [];
  const looks: AnchorId[] = [];
  for (const c of changes) {
    if (c.change === "slide") {
      const row = slideRow(c, r.op, before, after);
      if (row !== null) slides.push(row);
      continue;
    }
    if (c.change === "piece") {
      pieces.push(pieceRow(c, r.op, placeOf(c.anchor)));
      continue;
    }
    if (c.change === "moved") {
      said.push(`{${c.anchor}} ${placeOf(c.anchor)}: moved back`);
      continue;
    }
    if (c.change === "chart") {
      said.push(`{${c.anchor}} ${placeOf(c.anchor)}: chart back, ${c.what.join(", ")}`);
      continue;
    }
    const line = wordsLine(c, placeOf(c.anchor), before.words(c.anchor), after.words(c.anchor));
    if (line === null) looks.push(c.anchor);
    else said.push(line);
  }
  const members = looksBack(r, looks, after);
  if (members.length > 0)
    said.push(`look back on ${members.length} ${members.length === 1 ? "piece" : "pieces"}:`);
  const first = changes[0];
  const facts: BatchFacts = {
    asked: [
      {
        op: r.op,
        kind: "revert_ops",
        anchors: changes.map((c) => c.anchor),
        slide: first === undefined || !("slide" in first) ? 1 : first.slide,
        label: opsText(r.reverting),
        guard: "label",
        klass: null,
      },
    ],
    words: [],
    pieces,
    slides,
    made: [],
    fit: [],
    departures: { added: [], fixed: [], left: [] },
    removedWith: [],
    reach: null,
    surfaces: surfacesOf(r.view.state, r.after),
    boxes: [],
    order: orderOf(
      r.view.state,
      r.after,
      slides.map((s) => s.anchor),
      after,
    ),
    said,
    members,
    deckWide: [],
    classes: [],
    formats: [],
    notes: [],
  };
  return { facts, changed: changes.map((c) => c.anchor) };
}
