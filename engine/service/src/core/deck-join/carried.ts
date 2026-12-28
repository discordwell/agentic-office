// A box or a line that one side carried to another place of the deck, while the other did something to it or to the slide
// at either end of the way. It is one decision, taken once: whatever becomes of it, it stands in one place.
import type { Act, Place } from "../deck-compare/acts.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import type { BodyDiff } from "../deck-compare/text.ts";
import { plainText } from "../pieces/text.ts";
import type { TextBody } from "../pml/index.ts";
import type { Merge } from "./merge.ts";
import type { Walked } from "./turn.ts";
import { wroteInLine, wroteInPiece } from "./wrote.ts";

const pathOf = (p: PieceAt): string => p.path.join(".");

/** By its act, a box that went from a slide of the base to one of the other deck. */
interface Way {
  readonly from: { readonly slide: number; readonly piece: PieceAt };
  readonly to: { readonly slide: number; readonly piece: PieceAt };
}
function waysOf({ diff, acts }: Walked): Map<Act, Way> {
  const [from, to] = [new Map<Act, Way["from"]>(), new Map<Act, Way["to"]>()];
  for (const s of diff.slides) {
    for (const piece of s.sheet.gone) {
      const act = acts.of(piece, "gone");
      if (act?.kind === "moved") from.set(act, { slide: s.a, piece });
    }
    for (const piece of s.sheet.added) {
      const act = acts.of(piece, "added");
      if (act?.kind === "moved") to.set(act, { slide: s.b, piece });
    }
  }
  return new Map([...from].flatMap(([act, f]) => (to.has(act) ? [[act, { from: f, to: to.get(act) as Way["to"] }] as const] : [])));
}

type Whose = "now's" | "theirs'" | "taken out of theirs";
type Lines = ReadonlyMap<string, Whose>;

export class Carried {
  readonly #m: Merge;
  readonly #theirs: Map<Act, Way>;
  readonly #now: Map<Act, Way>;
  readonly #goes = new Map<Act, boolean>();
  #lines: Lines | null = null;
  /** Boxes of now that stand elsewhere since theirs' way is to stand, by now's slide. */
  readonly cut: { readonly slide: number; readonly piece: PieceAt }[] = [];

  constructor(m: Merge) {
    this.#m = m;
    [this.#theirs, this.#now] = [waysOf(m.t), waysOf(m.n)];
  }

  /** Whether the box that this act carried goes to the slide theirs has it on; true for any other act. */
  goes(act: Act): boolean {
    const way = this.#theirs.get(act);
    if (way === undefined) return true;
    const had = this.#goes.get(act);
    if (had !== undefined) return had;
    const goes = this.#decided(act, way);
    this.#goes.set(act, goes);
    return goes;
  }

  #decided(act: Act, { from, to }: Way): boolean {
    const m = this.#m;
    const slides = m.n.diff.slidePairs;
    const target = [...m.t.diff.slidePairs].find(([, b]) => b === to.slide)?.[0];
    const [here, there] = [slides.get(from.slide), target === undefined ? undefined : slides.get(target)];
    const at = (slide: number, piece: PieceAt): Place => ({ slide, unit: "box", path: piece.path });
    const own = m.n.diff.slides.find((s) => s.a === from.slide)?.sheet;
    const now = here === undefined ? undefined : own === undefined || own.pairs.size === 0 ? from.piece : [...own.pairs].find(([a]) => pathOf(a) === pathOf(from.piece))?.[1];
    if (target !== undefined && there === undefined) return m.clash(act, here === undefined || now === undefined ? null : at(here, now));
    // With the slide it was on it would be gone, and it was taken off that one first.
    if (here === undefined) return true;
    if (now === undefined) {
      const mine = [...this.#now].find(([, w]) => w.from.slide === from.slide && pathOf(w.from.piece) === pathOf(from.piece))?.[1];
      if (mine === undefined) return m.clash(act, null);
      if (mine.to.slide === there) return false;
      const goes = m.clash(act, at(mine.to.slide, mine.to.piece));
      if (goes) this.cut.push(mine.to);
      return goes;
    }
    const did = own?.pieces.find((d) => pathOf(d.a) === pathOf(from.piece));
    return did === undefined || m.clash(act, at(here, now), wroteInPiece(did) ? "now" : null);
  }

  /** A box that theirs took out of a slide, where now carried it to another: whose is to stand is asked, and it goes there too. */
  takenOut(act: Act, slide: number, piece: PieceAt): void {
    const to = [...this.#now.values()].find((w) => w.from.slide === slide && pathOf(w.from.piece) === pathOf(piece))?.to;
    if (to !== undefined && this.#m.clash(act, { slide: to.slide, unit: "box", path: to.piece.path })) this.cut.push(to);
  }

  /** Of a line's words, which of the two sides carried it to another box while the other did something else to it. */
  line(words: string): Whose | undefined {
    this.#lines ??= this.#linesOf();
    return this.#lines.get(words);
  }
  #linesOf(): Lines {
    interface Body {
      readonly key: string;
      readonly diff: BodyDiff;
      readonly from: TextBody | null;
      readonly to: TextBody | null;
    }
    const bodies = ({ diff }: Walked): Body[] =>
      diff.slides.flatMap((s) => s.sheet.pieces.flatMap((p): Body[] => (p.body === null ? [] : [{ key: `${s.a} ${pathOf(p.a)}`, diff: p.body, from: p.a.piece.text, to: p.b.piece.text }])));
    const said = (body: TextBody | null, n: number): string => (body?.paragraphs[n] === undefined ? "" : plainText(body.paragraphs[n]));
    const [theirs, now] = [bodies(this.#m.t), bodies(this.#m.n)];
    // The only line of a box leaves an empty one behind, and fills one.
    const isBlank = (text: string): boolean => text.trim() === "";
    const goneIn = (b: Body): number[] => [...b.diff.gone, ...b.diff.pairs.filter((k) => !isBlank(said(b.from, k.a)) && isBlank(said(b.to, k.b))).map((k) => k.a)];
    const newIn = (some: readonly Body[]): Set<string> => new Set(some.flatMap((b) => [...b.diff.added, ...b.diff.pairs.filter((k) => isBlank(said(b.from, k.a)) && !isBlank(said(b.to, k.b))).map((k) => k.b)].map((n) => said(b.to, n))));
    const [newT, newN] = [newIn(theirs), newIn(now)];
    return new Map(
      theirs.flatMap((body) =>
        goneIn(body).flatMap((n): (readonly [string, Whose])[] => {
          const words = said(body.from, n);
          const mine = now.find((b) => b.key === body.key);
          if (isBlank(words) || mine === undefined) return [];
          const own = mine.diff.pairs.find((k) => k.a === n);
          const [isGone, wrote] = [goneIn(mine).includes(n), own !== undefined && wroteInLine(own)];
          if (newT.has(words)) return wrote || (isGone && newN.has(words)) ? [[words, "now's"]] : isGone ? [[words, "theirs'"]] : [];
          return isGone && newN.has(words) ? [[words, "taken out of theirs"]] : [];
        }),
      ),
    );
  }
}
