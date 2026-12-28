// What a comparison of two decks knows of each side, and the one rule for a property that both state otherwise: it is
// a change where a reader sees it differ. Where a program wrote the whole deck anew and nothing here knows how the
// property is drawn, the units that were spelled alike before tell the program's own way from a person's hand.
import type { PartName } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Spelling } from "./canon.ts";
import { looksSame, type Seen, type SeenBy } from "./seen.ts";
import { targetOf, tokensOf, type DeckSide } from "./side.ts";
import { statedIn, type Bag, type Stated } from "./stated.ts";

/** A property that two units state otherwise, each in one spelling; null where one states none. */
export interface PropDiff {
  readonly key: string;
  readonly a: string | null;
  readonly b: string | null;
  readonly seenA: Seen | null;
  readonly seenB: Seen | null;
}

export class SideCtx {
  readonly s: DeckSide;
  /** What a slide is called in both decks, by its part: set once the slides are paired. */
  slideName: ReadonlyMap<PartName, string> = new Map();
  readonly #spellings = new Map<PartName, Spelling>();
  readonly #stated = new Map<string, Stated>();

  constructor(s: DeckSide) {
    this.s = s;
  }

  tokens(part: PartName): XmlTokens {
    return tokensOf(this.s, part);
  }

  spelling(part: PartName): Spelling {
    const had = this.#spellings.get(part);
    if (had !== undefined) return had;
    const made: Spelling = { t: this.tokens(part), part, target: (id) => this.target(part, id) };
    this.#spellings.set(part, made);
    return made;
  }

  target(part: PartName, id: string): string {
    return targetOf(this.s, part, id, (p) => this.slideName.get(p) ?? `the slide ${p}`);
  }

  stated(part: PartName, el: number | undefined, bag: Bag): Stated {
    if (el === undefined) return statedIn(this.spelling(part), el, bag);
    const key = `${part}|${el}`;
    const had = this.#stated.get(key);
    if (had !== undefined) return had;
    const made = statedIn(this.spelling(part), el, bag);
    this.#stated.set(key, made);
    return made;
  }
}

/** How often a spelling of `a` became each spelling of `b`, by the property. */
class Ways {
  readonly #by = new Map<string, Map<string, number>>();

  saw(key: string, a: string | null, b: string | null): void {
    const at = `${key}|${a ?? ""}`;
    const to = this.#by.get(at) ?? new Map<string, number>();
    to.set(b ?? "", (to.get(b ?? "") ?? 0) + 1);
    this.#by.set(at, to);
  }

  /** Whether the program that wrote `b` spells `a` so wherever it stands: all of them, or most of several. */
  isWay(key: string, a: string | null, b: string | null): boolean {
    const to = this.#by.get(`${key}|${a ?? ""}`);
    if (to === undefined) return false;
    const [this_, all] = [to.get(b ?? "") ?? 0, [...to.values()].reduce((n, x) => n + x, 0)];
    return this_ === all || (this_ > 1 && this_ * 2 > all);
  }

  /** Whether another unit was spelled so before and is spelled otherwise now, so that this one can be told from it. */
  isTold(key: string, a: string | null): boolean {
    return (this.#by.get(`${key}|${a ?? ""}`)?.size ?? 0) > 1;
  }
}

export interface Properties {
  readonly stated: Stated;
  readonly seen: SeenBy;
}

export class Ctx {
  readonly a: SideCtx;
  readonly b: SideCtx;
  /** One of the two was written anew by another program than the other. */
  readonly rewritten: boolean;
  readonly ways: Ways = new Ways();

  constructor(a: SideCtx, b: SideCtx, rewritten: boolean) {
    this.a = a;
    this.b = b;
    this.rewritten = rewritten;
  }

  /** The properties of one kind of unit that both state otherwise and that do not look the same. */
  differing(kind: string, x: Properties, y: Properties): PropDiff[] {
    const out: PropDiff[] = [];
    for (const key of new Set([...x.stated.keys(), ...y.stated.keys()])) {
      const [a, b] = [x.stated.get(key) ?? null, y.stated.get(key) ?? null];
      const [seenA, seenB] = [x.seen.get(key) ?? null, y.seen.get(key) ?? null];
      const known = seenA !== null && seenB !== null;
      if (this.rewritten && !known) this.ways.saw(`${kind} ${key}`, a, b);
      if (a === b || (known && looksSame(seenA, seenB))) continue;
      out.push({ key: `${kind} ${key}`, a, b, seenA, seenB });
    }
    return out;
  }

  /** Whether a person made this difference, as far as the two files show it. */
  isChange(d: PropDiff): boolean {
    if (!this.rewritten || (d.seenA !== null && d.seenB !== null)) return true;
    return !this.ways.isWay(d.key, d.a, d.b);
  }
}
