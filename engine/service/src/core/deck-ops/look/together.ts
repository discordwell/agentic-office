// A new size for words of several, kept together (set_look's upTo): what each paragraph of the unit takes, worked out
// over the whole unit from the sizes its words are drawn at, so a heading stays larger than the lines under it.
import { sizedRunsAt } from "../../pieces/text-sizes.ts";
import { effectiveRun } from "../../pml/index.ts";
import { askedSize } from "../../deck-write/asked-size.ts";
import type { BodyLoc } from "../../deck-write/units.ts";
import type { Resolved } from "./resolve.ts";
import type { SetLook } from "./set-look.ts";
import type { LookSet } from "./sets.ts";
import type { LookWork } from "./work.ts";

/** The look a paragraph takes, with the size of each of its runs in hundredths where they differ, else null. */
export interface Sized {
  readonly set: LookSet;
  readonly runs: readonly number[] | null;
}

interface At {
  readonly loc: BodyLoc;
  readonly p: number;
}

const hundredths = (pt: number): number => Math.round(pt * 100);
const plain = (set: LookSet): Sized => ({ set, runs: null });

/** What each paragraph of `ps` takes of `set`, whose size is one for all words but where the op keeps several apart. */
export function sizedSets(
  w: LookWork,
  op: SetLook,
  ps: readonly At[],
  set: LookSet,
  index: number,
): Resolved<(at: At) => Sized> {
  const pt = op.set.sizePt;
  if (op.upTo === undefined || pt == null) return { ok: true, value: () => plain(set) };
  const { deck } = w.state;
  const words = ps.flatMap(({ loc, p }) => sizedRunsAt(deck, loc.slide, loc.at, loc.body, p));
  const asked = askedSize(words, { pt, upTo: op.upTo }, index, Object.keys(op.set).length === 1);
  if ("code" in asked) return { ok: false, reason: asked };
  const { becomes } = asked;
  if (becomes === null) return { ok: true, value: () => plain(set) };
  return {
    ok: true,
    value: ({ loc, p }) => {
      const runs = (loc.body.paragraphs[p]?.runs ?? []).map((_, j) =>
        hundredths(becomes(effectiveRun(deck, loc.slide, loc.at, p, j).sizePt)),
      );
      const [first] = runs;
      if (first !== undefined && runs.every((sz) => sz === first))
        return plain({ ...set, run: { ...set.run, sz: first } });
      const { sz: _, ...run } = set.run;
      return { set: { ...set, run }, runs };
    },
  };
}
