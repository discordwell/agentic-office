// What changed on one slide, as the card says it to a person: every change of the turn by what a person calls it. A
// title or a subtitle filled, reworded or emptied; bullets added, deleted, shortened, lengthened or reworded; bullets
// moved to or from another slide, or within one; table cells and notes changed; pieces added, deleted, moved, resized
// or given another picture or alt text, each by what it shows; a table's rows and columns and a chart's data
// (deck-pieces.ts, deck-chart.ts); a look changed. A piece that moved is said once, with its members, and not again as
// "formatting".
import type { AnchorId, SlideKey } from "@agentic-office/types";
import { unitText } from "../deck-write/lines.ts";
import type { Unit } from "../deck-write/units.ts";
import { words } from "../ops/words.ts";
import { placeholderName, type PieceModel } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { pieceLabel } from "../pieces/views.ts";
import { chartRowLines } from "./deck-chart.ts";
import { lookLines } from "./deck-look.ts";
import { movedParagraphs, outOfOrder } from "./deck-order.ts";
import { addedLines, tableLines } from "./deck-pieces.ts";
import type { DeckState } from "./deck-units.ts";

export interface Pair {
  readonly anchor: AnchorId;
  readonly was: Unit | null;
  readonly now: Unit | null;
}
type PieceUnit = Extract<Unit, { kind: "piece" | "member" }>;

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;
const textOf = (u: Unit | null): string | null => (u === null ? null : unitText(u));
const isPiece = (u: Unit | null): u is PieceUnit => u?.kind === "piece" || u?.kind === "member";
const TITLED = new Set(["title", "ctrTitle", "subTitle"]);
/** The piece a unit is or sits in: the one a paragraph's or a cell's text belongs to. */
function holderOf(u: Unit): PieceModel | null {
  if (u.kind === "piece" || u.kind === "member" || u.kind === "cell") return u.piece;
  return u.kind === "paragraph" || u.kind === "bullet_group" ? u.body.piece : null;
}
const titled = (u: Unit | null): boolean =>
  u !== null && TITLED.has(holderOf(u)?.placeholder?.type ?? "");
const isNotes = (u: Unit): boolean =>
  u.kind === "notes" || (u.kind === "paragraph" && u.body.path[0] === -1);
const inCell = (u: Unit): boolean =>
  u.kind === "cell" || (u.kind === "paragraph" && u.body.cell !== null);
const allText = (p: PieceModel): string =>
  (p.text?.paragraphs ?? []).map(plainText).join(" ").trim();
const moved = (a: PieceModel, b: PieceModel): boolean =>
  a.box.x !== b.box.x || a.box.y !== b.box.y || a.box.w !== b.box.w || a.box.h !== b.box.h;
const touched = (a: PieceModel, b: PieceModel): boolean =>
  moved(a, b) || a.picture?.media !== b.picture?.media || a.alt !== b.alt;

/** A piece as a person points at it: a placeholder by its role ("the left box"), else its label, with a few words. */
function pieceWords(state: DeckState, u: PieceUnit): string {
  // A placeholder of words by its role, as the views name it; one holding a picture or a chart by what it shows.
  const role = u.piece.placeholder === null ? null : placeholderName(state.deck, u.slide, u.piece);
  const words = u.piece.kind === "text" && !TITLED.has(u.piece.placeholder?.type ?? "");
  if (role !== null && words) return `the ${role} box`;
  const label = pieceLabel(u.piece, placeholderName(state.deck, u.slide, u.piece));
  const text = allText(u.piece);
  return label.includes('"') || text === "" || text.length > 40 ? label : `${label} "${text}"`;
}

/** A title or subtitle filled, reworded or emptied: "title added", "subtitle reworded". */
function titleLines(base: DeckState, draft: DeckState, pairs: readonly Pair[]): string[] {
  return pairs.flatMap(({ was, now }) => {
    const u = now ?? was;
    if (!isPiece(u) || !TITLED.has(u.piece.placeholder?.type ?? "")) return [];
    const a = isPiece(was) ? allText(was.piece) : "";
    const b = isPiece(now) ? allText(now.piece) : "";
    if (a === b) return [];
    const name = placeholderName((now === null ? base : draft).deck, u.slide, u.piece) ?? "title";
    return [`${name} ${a === "" ? "added" : b === "" ? "emptied" : "reworded"}`];
  });
}

/** "3 bullets shortened", "1 bullet added", from the box paragraphs of a slide whose words changed. */
function bulletLines(pairs: readonly Pair[]): string[] {
  const count = { shortened: 0, lengthened: 0, reworded: 0, added: 0, deleted: 0 };
  for (const { was, now } of pairs) {
    const a = textOf(was);
    const b = textOf(now);
    if (a === b) continue;
    if (a === null) count.added++;
    else if (b === null) count.deleted++;
    else {
      const d = words(b).length - words(a).length;
      if (d < 0) count.shortened++;
      else if (d > 0) count.lengthened++;
      else count.reworded++;
    }
  }
  return Object.entries(count)
    .filter(([, n]) => n > 0)
    .map(([what, n]) => `${plural(n, "bullet")} ${what}`);
}

/** "1 cell changed", "notes changed": a table's cells and the slide's notes, which are no bullets. */
function cellAndNotesLines(pairs: readonly Pair[]): string[] {
  const differ = (p: Pair, is: (u: Unit) => boolean): boolean => {
    const u = p.now ?? p.was;
    return u !== null && is(u) && textOf(p.was) !== textOf(p.now);
  };
  const cells = pairs.filter((p) => differ(p, inCell)).length;
  const notes = pairs.some((p) => differ(p, isNotes));
  return [
    ...(cells === 0 ? [] : [`${plural(cells, "cell")} changed`]),
    ...(notes ? ["notes changed"] : []),
  ];
}

/** Bullets moved here from another slide, from here to another, or within the slide. */
function movedLines(key: SlideKey, pairs: readonly Pair[], gone: ReadonlySet<AnchorId>): string[] {
  const count = new Map<string, number>();
  const add = (line: string): void => void count.set(line, (count.get(line) ?? 0) + 1);
  for (const { anchor, was, now } of pairs) {
    if (!gone.has(anchor) || was === null || now === null) continue;
    if (was.slide.key === now.slide.key) add("moved");
    else if (was.slide.key === key) add(`moved to slide ${now.index + 1}`);
    else add(`moved here from slide ${was.index + 1}`);
  }
  return [...count].map(([what, n]) => `${plural(n, "bullet")} ${what}`);
}

/** A piece in both drafts moved, resized, or given another picture or alt text, by what it shows. */
function touchedLines(draft: DeckState, was: PieceUnit, now: PieceUnit): string[] {
  const a = was.piece;
  const b = now.piece;
  const name = pieceWords(draft, now);
  const replaced = a.picture !== null && a.picture.media !== b.picture?.media;
  const alt = a.alt === b.alt ? null : `alt text now "${b.alt ?? ""}"`;
  const frame = moved(a, b) ? "" : ", same frame";
  return [
    ...(moved(a, b)
      ? [`${name} ${a.box.w === b.box.w && a.box.h === b.box.h ? "moved" : "resized"}`]
      : []),
    // A replaced picture is one line: "picture "P" replaced, same frame; alt text now "..."".
    ...(replaced ? [`${name} replaced${frame}${alt === null ? "" : `; ${alt}`}`] : []),
    ...(!replaced && alt !== null ? [`${name}: ${alt}`] : []),
  ];
}

/** Top-level pieces added, deleted, moved, resized, or given another picture or alt text, each by what it shows. */
function pieceLines(base: DeckState, draft: DeckState, pairs: readonly Pair[]): string[] {
  return pairs.flatMap(({ was, now }): string[] => {
    if (isPiece(was) && was.kind === "piece" && now === null)
      return [`${pieceWords(base, was)} deleted`];
    const told = (u: PieceUnit): boolean => u.piece.kind !== "text";
    if (was === null && isPiece(now) && now.kind === "piece" && now.piece.placeholder === null)
      return told(now) ? [] : [`${pieceWords(draft, now)} added`];
    if (!isPiece(was) || !isPiece(now) || now.kind !== "piece") return [];
    if (tableLines([{ was, now }]).length > 0) return [];
    return touchedLines(draft, was, now);
  });
}

/**
 * "reading order: the table now after the text box": a top-level piece whose place among the slide's others changed,
 * which is the order a screen reader reads them in.
 */
function orderLines(draft: DeckState, pairs: readonly Pair[]): string[] {
  const both = pairs.flatMap(({ anchor, was, now }) =>
    isPiece(was) && isPiece(now) && was.kind === "piece" && now.kind === "piece"
      ? [{ anchor, was, now }]
      : [],
  );
  const by = (k: "was" | "now"): AnchorId[] =>
    [...both].sort((a, b) => (a[k].path[0] ?? 0) - (b[k].path[0] ?? 0)).map((p) => p.anchor);
  const after = by("now");
  const moved = outOfOrder(by("was"), after);
  const name = (a: AnchorId | undefined): string | null => {
    const u = both.find((p) => p.anchor === a)?.now;
    return u === undefined ? null : pieceWords(draft, u);
  };
  return after.flatMap((a, i) => {
    if (!moved.has(a)) return [];
    const prev = name(after[i - 1]);
    return [`reading order: ${name(a)} now ${prev === null ? "read first" : `after ${prev}`}`];
  });
}

/** "section "Why" → "Costs"": a slide the turn put in another section, or whose section it renamed. */
function sectionLines(base: DeckState, draft: DeckState, key: SlideKey): string[] {
  const of = (s: DeckState): string | null =>
    s.deck.sections.find((x) => x.slides.some((k) => k === key))?.name ?? null;
  const a = of(base);
  const b = of(draft);
  return a === b
    ? []
    : [`section ${a === null ? "none" : `"${a}"`} → ${b === null ? "none" : `"${b}"`}`];
}

/** Every line of one slide's row of the card, from the units of both drafts. */
export function changeLines(
  base: DeckState,
  draft: DeckState,
  key: SlideKey,
  all: readonly Pair[],
): string[] {
  const shifted = movedParagraphs(
    new Map(all.map((p) => [p.anchor, p.was] as const)),
    new Map(all.map((p) => [p.anchor, p.now] as const)),
  );
  const near = all.filter((p) => p.was?.slide.key === key || p.now?.slide.key === key);
  const here = near.filter((p) => (p.now ?? p.was)?.slide.key === key);
  const tops = here.filter(({ was, now }) => isPiece(was) && isPiece(now) && now.kind === "piece");
  const steady = (u: Unit): boolean =>
    !tops.some(
      ({ was, now }) =>
        isPiece(was) &&
        isPiece(now) &&
        now.path[0] === holderPath(u) &&
        touched(was.piece, now.piece),
    );
  const bodies = here.filter((p) => {
    const u = p.now ?? p.was;
    return (
      u?.kind === "paragraph" && !isNotes(u) && !inCell(u) && !titled(u) && !shifted.has(p.anchor)
    );
  });
  return [
    ...titleLines(base, draft, here),
    ...bulletLines(bodies),
    ...cellAndNotesLines(here),
    ...movedLines(key, near, shifted),
    ...tableLines(here),
    ...addedLines(here),
    ...pieceLines(base, draft, here),
    ...orderLines(draft, here),
    ...chartRowLines(base, draft, here),
    ...sectionLines(base, draft, key),
    ...lookLines(
      base,
      draft,
      here.filter((p) => p.now !== null && steady(p.now)),
    ),
  ];
}

/** The top-level piece index a unit sits in, or -1 for a slide or its notes. */
function holderPath(u: Unit): number {
  if (u.kind === "slide" || u.kind === "notes") return -1;
  return (u.kind === "paragraph" || u.kind === "bullet_group" ? u.body.path[0] : u.path[0]) ?? -1;
}
