// What a comparison of two decks knows of each side, and the one rule for a property that both state otherwise: it is
// a change where a reader sees it differ. Where a program wrote the whole deck anew and nothing here knows how the
// property is drawn, the units that were spelled alike before tell the program's own way from a person's hand.
import type { PartName } from "@agentic-office/types";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Spelling } from "./canon.ts";
import type { News } from "./news.ts";
import { looksSame, seenSaid, type Seen, type SeenBy } from "./seen.ts";
import { targetOf, tokensOf, type DeckSide } from "./side.ts";
import { statedIn, type Bag, type Stated } from "./stated.ts";

/** A property that two units state otherwise, each in one spelling; null where one states none. */
export interface PropDiff {
  readonly key: string;
  readonly a: string | null;
  readonly b: string | null;
  readonly seenA: Seen | null;
  readonly seenB: Seen | null;
  /** The sort of unit it is of, as a title, whose looks a program can get wrong all at once. */
  readonly of?: string;
}

export const turnedProp = <T extends PropDiff>(p: T): T => ({ ...p, a: p.b, b: p.a, seenA: p.seenB, seenB: p.seenA });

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
  readonly #seen = new Set<string>();
  readonly #units = new Map<string, number>();

  /** One more unit of a kind was compared, whatever it states. */
  met(kind: string): void {
    this.#units.set(kind, (this.#units.get(kind) ?? 0) + 1);
  }

  /** `unit`: what stands behind it, which counts once however many pieces a program cut it into. */
  saw(key: string, a: string | null, b: string | null, unit: string | undefined): void {
    const at = `${key}|${a ?? ""}`;
    if (unit !== undefined) {
      const once = `${at}|${b ?? ""}|${unit}`;
      if (this.#seen.has(once)) return;
      this.#seen.add(once);
    }
    const to = this.#by.get(at) ?? new Map<string, number>();
    to.set(b ?? "", (to.get(b ?? "") ?? 0) + 1);
    this.#by.set(at, to);
  }

  /**
   * Whether the program that wrote `b` may have made it of `a` by itself. A hand's work is told from it where most
   * units that were spelled as `a` became one thing, and this one with at most one other became something else.
   */
  isWay(key: string, a: string | null, b: string | null): boolean {
    const to = this.#by.get(`${key}|${a ?? ""}`);
    if (to === undefined) return true;
    const counts = [...to.values()];
    const told = counts.reduce((n, x) => n + x, 0);
    // Units that state nothing in either deck are told by their number alone.
    const silent = a === null ? Math.max(0, (this.#units.get(key.slice(0, key.indexOf(" "))) ?? 0) - told) : 0;
    counts.push(silent);
    const all = told + silent;
    const own = to.get(b ?? "") ?? 0;
    return !(own <= 2 && all > 2 && Math.max(...counts) * 2 > all && own * 2 < all);
  }

  /** Whether every unit that looked as `a` looks as `b` now, and there are `enough`: the program's doing, or a hand's everywhere. */
  isEverywhere(key: string, a: string, b: string, enough: number): boolean {
    const to = this.#by.get(`${key}|${a}`);
    return to !== undefined && to.size === 1 && (to.get(b) ?? 0) >= enough;
  }

}

/** What each program says by its own measure or for its own letters: the face of scripts it has none for, its tabs. */
const OWN_WAY: ReadonlySet<string> = new Set(["run ea", "run cs", "run sym", "run outline", "paragraph tabs", "paragraph fontAlgn", "box stretch", "box tile", "box style"]);
/** What words take from their layout or style, and a program that writes a deck anew takes from the wrong one at times. */
const DOUBTED: ReadonlySet<string> = new Set(["run fill", "cell fill", "box fill"]);
/** The colours it then draws: black, white, its own blue. */
const FALLEN_BACK: ReadonlySet<string> = new Set(["000000", "FFFFFF", "729FCF"]);
/** What a program that knows nothing of it drops wherever it stands: it is gone by a hand where another one stayed. */
const LOSABLE: ReadonlySet<string> = new Set(["slide transition", "slide movements", "deck sections", "box diagram", "box object", "box media"]);

export interface Properties {
  readonly stated: Stated;
  readonly seen: SeenBy;
  readonly of?: string;
  /** The unit it stands in, as a run's paragraph. */
  readonly unit?: string;
}

export class Ctx {
  readonly a: SideCtx;
  readonly b: SideCtx;
  /** One of the two was written anew by another program than the other. */
  readonly rewritten: boolean;
  readonly ways: Ways = new Ways();
  /** The comparison that this one is, the other way round. */
  readonly #turned: Ctx | null;
  /** Once the decks are compared, what is asked beside tells nothing more of either. */
  isDone = false;
  /** The properties a program can lose of which both decks have one. */
  readonly #kept = new Set<string>();

  /** What another version of `a` put in, where the comparison is told. */
  readonly news: News | null;

  constructor(a: SideCtx, b: SideCtx, rewritten: boolean, news: News | null = null, turned: Ctx | null = null) {
    this.a = a;
    this.b = b;
    this.rewritten = rewritten;
    this.news = news;
    this.#turned = turned;
  }

  turned(): Ctx {
    return new Ctx(this.b, this.a, this.rewritten, null, this);
  }

  /** The properties of one kind of unit that both state otherwise and that do not look the same. */
  differing(kind: string, x: Properties, y: Properties): PropDiff[] {
    const out: PropDiff[] = [];
    if (this.rewritten && !this.isDone) this.ways.met(kind);
    for (const key of new Set([...x.stated.keys(), ...y.stated.keys()])) {
      if (this.rewritten && OWN_WAY.has(`${kind} ${key}`)) continue;
      const [a, b] = [x.stated.get(key) ?? null, y.stated.get(key) ?? null];
      const [seenA, seenB] = [x.seen.get(key) ?? null, y.seen.get(key) ?? null];
      const known = seenA !== null && seenB !== null;
      if (this.rewritten && !known && !this.isDone) this.ways.saw(`${kind} ${key}`, a, b, x.unit);
      if (this.rewritten && known && !this.isDone) this.ways.saw(`${kind} ${key} seen ${x.of ?? ""} ${a ?? ""}`, seenSaid(seenA), looksSame(seenA, seenB) ? seenSaid(seenA) : seenSaid(seenB), x.unit);
      if (a !== null && b !== null) this.#kept.add(`${kind} ${key}`);
      if (a === b || (known && looksSame(seenA, seenB))) continue;
      out.push({ key: `${kind} ${key}`, a, b, seenA, seenB, ...(x.of === undefined ? {} : { of: x.of }) });
    }
    return out;
  }

  /** Whether a colour is one that words or boxes have where a program lost their own: a plain one, or one of the theme. */
  isFallenBack(s: Seen): boolean {
    if (typeof s !== "object" || !("rgb" in s)) return true;
    const themes = [this.a, this.b].flatMap((side) => side.s.deck.masters.flatMap((m) => Object.values(m.theme.colors)));
    return FALLEN_BACK.has(s.rgb) || themes.some((rgb) => looksSame({ rgb, cover: s.cover }, s));
  }

  readonly isLosable = (key: string): boolean => LOSABLE.has(key);

  /** Whether a person made this difference, as far as the two files show it. */
  isChange(d: PropDiff): boolean {
    if (this.#turned !== null) return this.#turned.isChange(turnedProp(d));
    if (this.rewritten && LOSABLE.has(d.key) && (d.a === null || d.b === null)) return this.#kept.has(d.key);
    if (!this.rewritten) return true;
    if (d.seenA !== null && d.seenB !== null) return !this.ways.isEverywhere(`${d.key} seen ${d.of ?? ""} ${d.a ?? ""}`, seenSaid(d.seenA), seenSaid(d.seenB), d.a === null && DOUBTED.has(d.key) && this.isFallenBack(d.seenB) ? 1 : 3);
    return !this.ways.isWay(d.key, d.a, d.b);
  }
}
