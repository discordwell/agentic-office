// One pass of a save of a deck's folder: the lines somebody changed read (as-read.ts), compared with the folder as it was
// laid out (diff-deck.ts), sent as the typed tools' calls and written (writes.ts), the file read back against them
// (outcome.ts), and the folder laid out from it anew, with each line not written kept as it was typed. What a copied
// slide or piece still asks, a next pass writes. A pass works in memory, over a file it knows by a DeckPlace alone, and
// says nothing itself: `ao save` prints its receipt of what is given back here, and a program's call names its changes.
import type { VersionId } from "@agentic-office/files";
import { asRead } from "./as-read.ts";
import { cardsAhead } from "./cards-ahead.ts";
import type { Noted, Problem } from "./change.ts";
import { copiedOnto, nextOf, NO_COPIES, type Next } from "./copies.ts";
import { copyLines } from "./copy-lines.ts";
import { cutLater } from "./cut-later.ts";
import { folderDiff, type FolderDiff } from "./diff-deck.ts";
import type { DeckBase, Layout } from "./folder.ts";
import { keptFiles } from "./kept-files.ts";
import type { LaidOn } from "./laid-out.ts";
import { laterLines } from "./later-lines.ts";
import { beforeOf } from "./lone-words.ts";
import { withMadeDrawings } from "./made-drawing.ts";
import { withMadeSizes } from "./made-size.ts";
import { withMadeTables } from "./made-table.ts";
import type { OversAtOpen } from "./onto-nothing.ts";
import { passOutcome, type Outcome } from "./outcome.ts";
import { cutFrom } from "./repeats.ts";
import type { Sent } from "./send.ts";
import { slidesApart } from "./slides-apart.ts";
import { withNames } from "./slides-now.ts";
import { withStays } from "./stays.ts";
import { touchedOf } from "./touched.ts";
import type { DeckTurn } from "./turn.ts";
import { wholeLines } from "./whole-lines.ts";
import { andCarried, heldBy } from "./waits.ts";
import { writes, type Wrote } from "./writes.ts";

/** Passes of a save at most: copied slides' lines go in the second, those of the shapes it copies in the third. */
export const PASSES = 3;

/** The file a save works on, and what its first layout found. */
export interface DeckPlace extends Pick<LaidOn, "own" | "guide"> {
  /** A turn on the file as it stands. */
  open(): DeckTurn;
  /** The folder laid out from the file as it stands, by a turn that ends with it: with an agent's advice (laidFrom), or without (laidAsFiled). */
  layOut(t: DeckTurn, on: LaidOn): Promise<Layout>;
  /** A pass wrote the file, which is at `after` now. */
  wrote(after: VersionId): void;
  /** The file put back to its bytes at `before`, as if the pass had not been. */
  putBack(before: VersionId): Promise<void>;
  /** Nothing is done to suit what the lines ask. */
  readonly onlyAsked?: true;
  /** How far past its box each piece's words ran at the first layout. */
  readonly overs: OversAtOpen;
  /** Whether a line that names a file by this name finds one. */
  there(name: string): boolean;
}

/** What a pass leaves for the one after it. */
export interface Before {
  readonly again: Next;
  /** The pieces whose lines the first pass did not find on their own slides (repeats.ts). */
  readonly cut: ReadonlySet<string>;
}

export interface PassDone {
  /** The file as it reads now, and the turn that wrote it. */
  readonly read: Outcome<Wrote>;
  readonly diff: FolderDiff;
  /** The folder's files as the pass read them. */
  readonly mine: ReadonlyMap<string, string>;
  /** What the lines came to, but for the refusals the next pass takes up. */
  readonly done: Sent;
  /** The lines no change came from, each by the name its file has now, but for those the next pass writes. */
  readonly problems: readonly Problem[];
  /** The files that have another name now, as those of new slides not made yet do, by the one each had. */
  readonly moved: ReadonlyMap<string, string>;
  /** The lines this pass left out for good, with why. */
  readonly leftOut: readonly Pick<Problem, "at" | "why">[];
  readonly noted: readonly Noted[];
  /** The slides it touched, by anchor. */
  readonly touched: ReadonlySet<string>;
  /** The slides whose lines the next pass writes. */
  readonly filling: ReadonlySet<string>;
  /** The copies that ask more than their words whose slide did not copy unit for unit. */
  readonly unmapped: readonly string[];
  /** The folder's files that are not as the layout has them: the lines not written; null for a file that is not there. */
  readonly files: ReadonlyMap<string, string | null>;
  readonly cut: ReadonlySet<string>;
  /** What the next pass must write; null where nothing is left. */
  readonly again: Next | null;
}

/**
 * One pass over the folder `base` laid out and `given` as it is now. Null where the file is not the one it was laid out
 * from: nothing is written then.
 */
export async function savePass(
  place: DeckPlace,
  base: DeckBase,
  given: ReadonlyMap<string, string>,
  prev: Before | null,
): Promise<PassDone | null> {
  const only = prev?.again.files ?? null; // a pass before this wrote or refused every other line
  const apart = prev === null ? slidesApart(given, base) : { files: given, noted: [] };
  const cut = prev?.cut ?? cutFrom(base, apart.files);
  const named = withNames(base, apart.files);
  const { mine, noted, refused, whole, copied: cells, pieces } = asRead(named, apart.files, only, cut, place.there);
  const diff = folderDiff(base, mine, refused, cells, only !== null, pieces, prev?.again.slides, place.onlyAsked);
  const holds = heldBy(diff.problems);
  const t = place.open();
  const before = t.version();
  if (before !== base.version) {
    await t.close();
    return null;
  }
  // The new layout is the file read back in a turn of its own, never the draft the save made; the pieces' widths and
  // words before it name the words a box it made or narrowed leaves alone, and a line it wrote longer than its siblings
  // (lone-words.ts).
  const was = beforeOf(
    Object.values(base.files),
    new Set(diff.changes.flatMap((c) => c.anchors)),
    place.overs,
    Object.values(base.quiet).flat(),
  );
  const { own, guide } = place;
  const on = { base, own, was, flagged: new Set<string>(), ...(guide === undefined ? {} : { guide }) };
  const read = await passOutcome({
    base,
    mine,
    turned: await writes(t, diff.changes, diff.deleted, before, holds),
    before,
    wrote: (after) => place.wrote(after),
    putBack: () => place.putBack(before),
    layOut: (keep) => place.layOut(place.open(), { ...on, keep }),
    // A deletion that waits for a line left out is held with it.
    again: (without, late) =>
      writes(
        place.open(),
        diff.changes.flatMap((c) => (without.has(c) ? [] : [late.has(c) ? { ...c, after: "" } : c])),
        diff.deleted,
        before,
        andCarried(holds, without),
      ),
  });
  const { layout, agent } = read;
  const { sent, notSaved } = read.turned;
  const stands = !notSaved && !read.putBack;
  const touched = read.putBack ? new Set<string>() : touchedOf(sent, diff.deleted, base, layout);
  const done = withStays(withMadeSizes(withMadeTables(withMadeDrawings(read.done), layout), base, layout), base, layout);
  const { files: kept, moved } = keptFiles(
    agent,
    base,
    layout,
    done,
    diff.problems.map((q) => q.at),
    whole,
  );
  const files = new Map<string, string | null>(kept);
  const lay = (texts: ReadonlyMap<string, string | null>): void => texts.forEach((text, file) => files.set(file, text));
  const copied = copyLines(agent, base, layout, done, kept);
  lay(copied.texts);
  const laid = wholeLines(agent, base, layout, done, new Map([...kept, ...copied.texts]));
  lay(laid.texts);
  const first = cardsAhead(base, layout, done, new Map([...kept, ...copied.texts, ...laid.texts]));
  lay(first.texts);
  const textOf = (f: string): string | undefined => files.get(f) ?? layout.files.get(f)?.text;
  const onto = prev === null && stands ? copiedOnto(mine, base, layout, sent.made) : NO_COPIES;
  const fileOf = (slide?: string): string[] => layout.base.slides.filter((s) => s.anchor === slide).map((s) => s.file);
  // A refusal names a new slide's file by the name the layout gave it (keptFiles); a copy's line, in the next pass.
  const added = (file: string): string | undefined => (stands ? sent.made.get(file) : undefined);
  // A slide that stands takes such a line once the piece it is a copy of is there, copied by this pass, or the layout
  // whose place it goes in (diff-slide.ts, placeholder-form.ts).
  const standing = (file: string): string | undefined => base.slides.find((s) => s.file === file)?.anchor;
  const grown = (file: string): string | undefined =>
    stands && done.written.some((c) => c.at.file === file && (c.whole !== undefined || "layout" in c.op)) ? standing(file) : undefined;
  // An arrow waits for the pieces this pass makes on its slide, once.
  const pointed = (file: string): string | undefined => (prev === null && stands ? standing(file) : undefined);
  const filled = ({ at, later: waits }: Problem): string | undefined => added(at.file) ?? (waits === "arrow" ? pointed : grown)(at.file);
  const later = diff.problems.filter((q) => q.later !== undefined && filled(q) !== undefined);
  const filling = new Set(later.flatMap((q) => filled(q) ?? []));
  const next = new Set([...later, ...diff.problems.filter((q) => onto.answered.has(q.at.file))]);
  const cuts = cutLater(done.refused, diff.problems, next, { base: layout.base, textOf });
  const waiting = laterLines({ base, now: layout.base, agent, fileOf: (q) => fileOf(filled(q))[0], textOf }, later);
  lay(onto.texts);
  lay(cuts.texts);
  lay(waiting);
  const problems = diff.problems.flatMap((q) => {
    if (onto.answered.has(q.at.file) || later.includes(q)) return [];
    const to = moved.get(q.at.file);
    return to === undefined ? [q] : [{ ...q, at: { ...q.at, file: to } }];
  });
  return {
    read,
    diff,
    mine,
    done: { ...done, refused: cuts.refused },
    problems,
    moved,
    leftOut: [...diff.problems.filter((q) => !later.includes(q)), ...cuts.refused.map((r) => ({ at: r.change.at, why: r.why }))],
    noted: [...apart.noted, ...noted],
    touched,
    filling,
    unmapped: onto.unmapped,
    files,
    cut,
    again: nextOf(onto, copied.again, laid.again, new Set([...[...filling].flatMap(fileOf), ...cuts.texts.keys()]), first.again),
  };
}
