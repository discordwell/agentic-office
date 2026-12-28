// A deck's file laid out as its folder shows it: the projection whole, read in a turn of its own, with each piece's
// facts and ⚑ (departs.ts), those ⚑ that are the deck's own habits said once in deck.md (uneven.ts).
import type { GuideForm } from "@agentic-office/contracts/folder";
import type { VersionId } from "@agentic-office/files";
import type { FolderDeck } from "@agentic-office/service/ao/deck";
import { advisedIn, followed, saidFollowed } from "./advised.ts";
import { asFiled, givenBy, type Filed } from "./as-filed.ts";
import { withDepartures } from "./departs.ts";
import { faintLines, faintLooks, withFaint } from "./faint.ts";
import { layoutOf, type DeckBase, type Layout } from "./folder.ts";
import type { OnFlag } from "./backs.ts";
import { stillUnshown } from "./deck-way.ts";
import { quietOf, type Before } from "./lone-words.ts";
import { DeckUnreadable, wholeProjection, type DeckTurn } from "./turn.ts";
import { settled } from "./uneven.ts";
import type { OwnAtOpen } from "./untouched.ts";

/** A layout with the deck it is of. */
export interface FiledLayout extends Layout {
  readonly shown: FolderDeck;
  readonly filed: Filed;
}

/** What a layout goes on from. */
export interface LaidOn {
  /** The folder as it was laid out before; null for a first layout. */
  readonly base: DeckBase | null;
  /** What was the deck's own at the first layout; null where none was yet, so its deck is all its own. */
  readonly own: OwnAtOpen | null;
  /** At a save, the pieces before it (lone-words.ts). */
  readonly was: Before | null;
  /** The pieces whose files have an overflow's ⚑ that a save made. */
  readonly flagged: ReadonlySet<string>;
  /** Versions the turn's close keeps. */
  readonly keep: readonly VersionId[];
  readonly guide?: GuideForm;
}

/** The turn's file laid out as the file has it (as-filed.ts); the turn is closed. */
export async function laidAsFiled(t: DeckTurn, keep: readonly VersionId[] = []): Promise<FiledLayout> {
  const [version, bytes] = [t.version(), t.bytes()];
  const x = await wholeProjection(t);
  await t.close(keep);
  const d = asFiled(x, bytes);
  if (d === null) throw new DeckUnreadable("its slides do not read");
  const { laid, filed } = d;
  let given: ReturnType<typeof givenBy> | null = null;
  return {
    ...layoutOf(version, laid.x, { ...laid, quiet: {}, advised: {}, guide: null }),
    // A save alone asks for them, of the file it wrote.
    get sizes() {
      return (given ??= givenBy(filed)).sizes;
    },
    get paras() {
      return (given ??= givenBy(filed)).paras;
    },
    shown: laid.x,
    filed,
  };
}

/** The turn's file laid out from its projection whole; the turn is closed. */
export async function laidFrom(t: DeckTurn, { base, own, was, flagged, keep, guide }: LaidOn): Promise<Layout> {
  const version = t.version();
  const x = await wholeProjection(t);
  await t.close(keep);
  const before = base?.advised ?? {};
  const d = withDepartures(followed(x, before), t.bytes(), was, flagged);
  const unshown = stillUnshown(was?.quiet ?? quietOf(Object.values(base?.quiet ?? {}).flat()), was, x.header.places);
  const added: OnFlag = (v, f) => d.added(v, f) || unshown(v, f);
  const s = settled(withFaint(saidFollowed(d.x, before), d.faint, own?.faint ?? null), d.signs, own, added);
  const laid = {
    ...d,
    deckLines: [...d.deckLines, ...faintLines(d.faint, own?.faint ?? null), ...s.lines],
    quiet: s.quiet,
    advised: advisedIn(s.x, before),
    ...(guide === undefined ? {} : { guide }),
  };
  return {
    ...layoutOf(version, s.x, laid),
    overs: d.overs,
    sizes: d.sizes,
    paras: d.paras,
    ...(d.drawn === undefined ? {} : { drawn: d.drawn }),
    own: { signs: d.signs, habits: s.habits, faint: new Set(faintLooks(d.faint)) },
  };
}
