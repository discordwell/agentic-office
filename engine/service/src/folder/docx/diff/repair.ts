// One candidate at least 0.5 alike by the core's `similarity`, with no other within 0.05, gets its anchor back
// (`anchor_restored`); two within 0.05 are `anchor_dropped`, refused with both and the line given the best candidate's
// anchor to write, but two lines next to each other alike one block: that paragraph split, whose first line keeps its
// anchor. Anything else stays a delete and an insert. Every block still missing is deleted. A row under a new table's
// line is that table's, so it takes back no old row's anchor, however alike their words.
import type { AnchorId } from "@agentic-office/types";
import { bagOf, similarity } from "../../../core/compare/align.ts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { isNewTableLine } from "./apart.ts";
import { lineText } from "./line.ts";
import { moveCrossed } from "./moves.ts";
import { problem } from "./problems.ts";
import { isWhole, type Entry, type Seq, type Sink } from "./seq.ts";
import { dressed } from "./typed-again.ts";

/** How alike a retyped line must be to get its anchor back: a guess, not a measured bar. */
export const RESTORE_AT = 0.5;
/** A second candidate this close to the best makes the pairing ambiguous. */
export const AMBIGUOUS_WITHIN = 0.05;

/** A line's words as `similarity` compares them: a row's cells' texts, one after another. */
export function wordsOf(line: Anchored): string {
  if (line.kind === "block") return tokensMatchText(line.text);
  if (line.kind === "row") return line.cells.flat().map(tokensMatchText).join(" ");
  return line.raw;
}

/** How alike two lines' words are, by the core's Dice coefficient of word bags. */
export const likeness = (a: Anchored, b: Anchored): number =>
  similarity(bagOf(wordsOf(a)), bagOf(wordsOf(b)));

const sameClass = (a: Anchored, b: Anchored): boolean => (a.kind === "row") === (b.kind === "row");

interface Gap {
  readonly lines: readonly Entry[];
  readonly missing: readonly BaseEntry[];
  /** Every line of the sequence, in order. */
  readonly all: readonly Entry[];
}

/** The rows under a new table's line, up to the first line that is no row. */
function newTableRows(seq: Seq): Set<Entry> {
  const rows = new Set<Entry>();
  let under = false;
  for (const e of seq.entries) {
    if (isNewTableLine(e)) under = true;
    else if (e.line.kind !== "row") under = false;
    else if (under) rows.add(e);
  }
  return rows;
}

function gapsOf(view: BaseView, seq: Seq, present: ReadonlySet<AnchorId>): Gap[] {
  const base = view.groups.get(seq.group) ?? [];
  const made = newTableRows(seq);
  const spine = seq.entries.flatMap((e, k) =>
    e.base !== null && !e.refused ? [{ k, order: e.base.order }] : [],
  );
  const bounds = [{ k: -1, order: -1 }, ...spine, { k: seq.entries.length, order: base.length }];
  const out: Gap[] = [];
  for (let g = 1; g < bounds.length; g++) {
    const lo = bounds[g - 1] ?? { k: -1, order: -1 };
    const hi = bounds[g] ?? lo;
    const lines = seq.entries
      .slice(lo.k + 1, Math.max(lo.k + 1, hi.k))
      .filter(
        (e) =>
          e.base === null && !e.refused && !e.moved && e.line.kind !== "fixed" && !made.has(e),
      );
    const missing = base
      .slice(lo.order + 1, Math.max(lo.order + 1, hi.order))
      .filter(
        (b) => !present.has(b.anchor) && !seq.movedAway.has(b.anchor) && b.line.kind !== "fixed",
      );
    if (lines.length > 0 && missing.length > 0) out.push({ lines, missing, all: seq.entries });
  }
  return out;
}

interface Scored {
  readonly line: Entry;
  readonly block: BaseEntry;
  readonly score: number;
}

/**
 * Two lines next to each other, each as like the one block: that paragraph split in two, whose first line is the
 * paragraph's and the second a new one after it. False for any other rival.
 */
function splitOf(all: readonly Entry[], s: Scored, rival: Scored): Entry | false {
  if (rival.block !== s.block) return false;
  const [k, j] = [all.indexOf(s.line), all.indexOf(rival.line)];
  return Math.abs(k - j) === 1 ? (k < j ? s.line : rival.line) : false;
}

/** Pairs one gap; returns the blocks an ambiguous line could be, which stay where they are. */
function pairGap(gap: Gap, out: Sink): AnchorId[] {
  const spared: AnchorId[] = [];
  const scored: Scored[] = gap.lines
    .flatMap((line) =>
      gap.missing
        .filter((block) => sameClass(line.line, block.line))
        .map((block) => ({ line, block, score: likeness(line.line, block.line) })),
    )
    .sort((x, y) => y.score - x.score);
  const taken = new Set<unknown>();
  // A rival of the same words is no other reading: lines or blocks alike pair in order. The sort is stable, so ties
  // keep line, then block, order.
  const alike = (o: Scored, s: Scored): boolean =>
    o.line === s.line
      ? wordsOf(o.block.line) === wordsOf(s.block.line)
      : wordsOf(o.line.line) === wordsOf(s.line.line);
  for (const s of scored) {
    if (s.score < RESTORE_AT || taken.has(s.line) || taken.has(s.block)) continue;
    const rival = scored.find(
      (o) =>
        o !== s &&
        (o.line === s.line) !== (o.block === s.block) &&
        !taken.has(o.line === s.line ? o.block : o.line) &&
        s.score - o.score <= AMBIGUOUS_WITHIN &&
        !alike(o, s),
    );
    const split = rival === undefined ? false : splitOf(gap.all, s, rival);
    if (rival === undefined || split !== false) {
      const line = split === false ? s.line : split;
      taken.add(line);
      taken.add(s.block);
      line.base = s.block;
      line.line = dressed(line.line, s.block.line);
      out.notes.push({ note: "anchor_restored", at: line.line.at });
      continue;
    }
    taken.add(s.line);
    taken.add(s.block);
    const other = rival.line === s.line ? rival.block : s.block;
    taken.add(rival.line === s.line ? rival.block : rival.line);
    spared.push(s.block.anchor, other.anchor);
    const first = s.block;
    const said =
      rival.line === s.line
        ? `This line has no anchor, and it is as like {${first.anchor}} ("${wordsOf(first.line)}") as {${other.anchor}} ("${wordsOf(other.line)}"). Put the right anchor back at its start.`
        : `This line and line ${rival.line.line.at.line} have no anchor, and both are like {${first.anchor}} ("${wordsOf(first.line)}"). Put its anchor back on the line that is that paragraph.`;
    s.line.refused = true;
    if (rival.line !== s.line) rival.line.refused = true;
    out.problems.push(
      problem(
        { code: "anchor_dropped", capability: null, said },
        s.line.line.at,
        lineText(s.line.line),
        lineText({ ...s.line.line, anchor: first.anchor }),
      ),
    );
  }
  return spared;
}

/** Pairs each gap's lines with no anchor to its missing blocks, and returns the blocks still missing: deleted. */
export function repairAnchors(view: BaseView, seq: Seq, out: Sink): BaseEntry[] {
  if (isWhole(view, seq)) return [];
  const present = new Set([
    ...seq.spared,
    ...seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])),
  ]);
  const unnamed = seq.entries.filter((e) => e.base === null);
  const spared = gapsOf(view, seq, present).flatMap((gap) => pairGap(gap, out));
  moveCrossed(view, seq, unnamed.filter((e) => e.base !== null), out);
  const kept = new Set([
    ...spared,
    ...seq.spared,
    ...seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])),
  ]);
  return (view.groups.get(seq.group) ?? []).filter((b) => !kept.has(b.anchor));
}
