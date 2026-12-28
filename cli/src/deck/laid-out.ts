// A deck's file laid out as its folder shows it: the projection whole, read in a turn of its own, with each piece's
// facts and ⚑ (departs.ts), those ⚑ that are the deck's own habits said once in deck.md (uneven.ts).
import type { GuideForm } from "@agentic-office/contracts/folder";
import type { VersionId } from "@agentic-office/files";
import { advisedIn, followed, saidFollowed } from "./advised.ts";
import { withDepartures } from "./departs.ts";
import { faintLines, faintLooks, withFaint } from "./faint.ts";
import { layoutOf, type DeckBase, type Layout } from "./folder.ts";
import type { OnFlag } from "./backs.ts";
import { stillUnshown } from "./deck-way.ts";
import { quietOf, type Before } from "./lone-words.ts";
import { wholeProjection, type DeckTurn } from "./turn.ts";
import { settled } from "./uneven.ts";
import type { OwnAtOpen } from "./untouched.ts";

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
