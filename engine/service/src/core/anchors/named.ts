// Anchors by name. A version no map is kept of gets its anchors from what its units are, so the same file has the same
// anchors at every open and on every machine, and no two of its units share one. A unit is named by its own id in the
// file where it has one, else by its words, with what stands before it where they are few; units named alike are told
// apart by their order. A stored map holds each entry's name, so the units of the file's next version from another
// program, which can drop every id or number them anew, find the anchors they had (match.ts).
import type { AnchorId, AnchorMap, AnyAnchorEntry, DraftRev, RetiredAnchor } from "@agentic-office/types";
import { keptWith } from "../kept.ts";
import { matched, PART } from "./match.ts";
import { fresh, hash32, issuedBy } from "./mint.ts";

export interface UnitName {
  /** Its own id in the file, or "". */
  readonly id: string;
  /** Its kind and its words. */
  readonly own: string;
  /** What stands before it, where its own words name it too little; else "". */
  readonly place: string;
}

/** Words shorter than this name nothing alone, as a blank line's or "Signed:". */
const TELLING = 12;

/** What stands before a unit where that is asked for: its own words may name it alone. */
export const placedBy = (words: string, before: () => string): string => (words.length >= TELLING ? "" : before());

export const namedByWords = (kind: string, words: string, before: string, id = ""): UnitName => ({
  id: id === "" ? "" : `${kind}#${id}`,
  own: `${kind}\u0001${words}`,
  place: words.length >= TELLING ? "" : before,
});

const part = (text: string): string => hash32(text).toString(36).padStart(PART, "0");

/** A text and its part where it is the first of its file. */
interface First {
  readonly text: string;
  readonly part: string;
}
const firstOf = (text: string): First => ({ text, part: part(`${text}\u00020`) });
/** What a name comes of: its own words' part, those with what stands before them, and its id. */
interface Parts {
  readonly own: string;
  readonly placed: First;
  readonly id: First | null;
  /** The name where no unit before it has its words in its place, or its id. */
  readonly first: string;
}
const partsOf = keptWith<Parts>();
const partsIn = keptWith<readonly Parts[]>();
const partsFor = (name: UnitName): Parts =>
  partsOf(name, [], () => {
    const [own, placed, id] = [part(name.own), firstOf(`${name.own}\u0002${name.place}`), name.id === "" ? null : firstOf(name.id)];
    return { own, placed, id, first: `${own}${placed.part}${id?.part ?? ""}` };
  });

/** Names as stored entries hold them, no two of one file alike: those of the same words or the same id are counted. */
export class StoredNames {
  readonly #seen = new Map<string, number>();
  /** How many units before this one had the text. */
  #before({ text }: First): number {
    const n = this.#seen.get(text) ?? 0;
    this.#seen.set(text, n + 1);
    return n;
  }
  #named({ own, placed, id, first }: Parts): string {
    const [n, m] = [this.#before(placed), id === null ? 0 : this.#before(id)];
    if (n === 0 && m === 0) return first;
    const counted = (x: First, k: number): string => (k === 0 ? x.part : part(`${x.text}\u0002${k}`));
    return `${own}${counted(placed, n)}${id === null ? "" : counted(id, m)}`;
  }
  of(name: UnitName): string {
    return this.#named(partsFor(name));
  }
  /** The names of the units of a run, the very list of an earlier draft where they are the same. */
  ofRun(run: readonly UnitName[]): readonly string[] {
    const names = partsIn(run, [], () => run.map(partsFor)).map((p) => this.#named(p));
    const had = NAMES.get(run);
    if (had?.every((name, i) => name === names[i]) === true) return had;
    NAMES.set(run, names);
    return names;
  }
}
const NAMES = new WeakMap<readonly UnitName[], readonly string[]>();

export function storedNames(names: readonly UnitName[]): string[] {
  const stored = new StoredNames();
  return names.map((n) => stored.of(n));
}

/** The anchor a stored name gives, from its id where it has one; never one in `issued`. */
export function anchorNamed(name: string, issued: ReadonlySet<AnchorId>): AnchorId {
  const from = name.length > 2 * PART ? name.slice(2 * PART) : name;
  return fresh((draw) => hash32(`${from}\u0000${draw}`), issued);
}

const NONE: ReadonlySet<AnchorId> = new Set();
const drawnFirst = keptWith<readonly AnchorId[]>();

/** The anchors these names give in a file no version of which is known: each the first it draws that none before it has. */
export function anchorsNamed(runs: readonly (readonly string[])[]): AnchorId[] {
  const issued = new Set<AnchorId>();
  return runs.flatMap((names) =>
    drawnFirst(names, [], () => names.map((name) => anchorNamed(name, NONE))).map((first, i) => {
      const anchor = issued.has(first) ? anchorNamed(names[i] ?? "", issued) : first;
      issued.add(anchor);
      return anchor;
    }),
  );
}

/** A map in the making: each unit has the anchor it had in `last`, its file's last known version, or one by its name. */
export class NamedMap<E extends AnyAnchorEntry> {
  readonly #last: AnchorMap<E> | undefined;
  readonly #issued: Set<AnchorId>;

  constructor(last?: AnchorMap<E>) {
    this.#last = last;
    this.#issued = last === undefined ? new Set() : issuedBy(last);
  }

  /** The anchors of these units, which stood among the entries of `last` that `among` holds for. */
  anchors(names: readonly string[], among: (e: E) => boolean = () => true): AnchorId[] {
    const had = matched(names, (this.#last?.entries ?? []).filter(among));
    return names.map((name, i) => {
      const anchor = had[i] ?? anchorNamed(name, this.#issued);
      this.#issued.add(anchor);
      return anchor;
    });
  }

  of(entries: readonly E[]): AnchorMap<E> {
    return { entries, retired: retiredSince(this.#last, entries) };
  }
}

/** The anchors never minted again once `entries` stand for `last`'s: those it had retired, and those gone since. */
export function retiredSince(
  last: AnchorMap<AnyAnchorEntry> | undefined,
  entries: readonly AnyAnchorEntry[],
): RetiredAnchor[] {
  if (last === undefined) return [];
  const live = new Set(entries.map((e) => e.anchor));
  const gone = last.entries.filter((e) => !live.has(e.anchor));
  return [
    ...last.retired,
    ...gone.map((e) => ({ anchor: e.anchor, byOp: null, inDraft: 0 as DraftRev })),
  ];
}
