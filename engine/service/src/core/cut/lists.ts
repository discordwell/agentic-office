// The lists of a cut go on at the numbers their items have in the long file, and keep their own numbers there: the levels
// of a list's definition start at what its first item in the cut counts. Where a cut leaves items out between two that it
// has, those after the gap are items of a new list like theirs, since one definition starts once. Programs differ in what
// they make of a start that a list sets over its definition's: most count the levels above an item from the definition
// alone, and some start a level there again each time. So such a start is given only to a list's own level, and only where
// both readings show the numbers of the long file.
import type { CountedItem } from "../projection/index.ts";
import { levelsOf, ListCounter, type Numbering, type StyleSheet } from "../styles/index.ts";

/** A paragraph of the cut that a list numbers, by its element, and what it counts in the long file. */
export interface CutItem extends CountedItem {
  readonly el: number;
}
/** Where levels start, by level from 0. */
export type Starts = ReadonlyMap<number, number>;
/** A new list of the cut: like list `from` of the file, its definition `abstract` a copy of `copyOf`. */
export interface MoreList {
  readonly numId: number;
  readonly from: number;
  readonly abstract: string;
  readonly copyOf: string;
}

type Num = Numbering["nums"] extends ReadonlyMap<number, infer N> ? N : never;
type Levels = Numbering["abstracts"] extends ReadonlyMap<string, infer L> ? L : never;
/** Whether a start that a list sets holds once, or each time that the level starts. */
type Reading = "once" | "again";
const READINGS: readonly Reading[] = ["once", "again"];

const upTo = (counts: readonly number[]): Starts => new Map(counts.map((start, ilvl) => [ilvl, start] as const));

export class CutLists {
  /** Where the levels of a definition start in the cut, and those that a list sets itself. */
  readonly definitions: Map<string, Starts> = new Map();
  readonly starts: Map<number, Starts> = new Map();
  readonly more: MoreList[] = [];
  private readonly sheet: StyleSheet;
  private readonly numbering: Numbering;
  private readonly nums: Map<number, Num>;
  private readonly abstracts: Map<string, Levels>;
  private readonly used = new Set<number | string>();
  private next: number;

  constructor(numbering: Numbering, sheet: StyleSheet) {
    this.numbering = numbering;
    this.sheet = sheet;
    this.nums = new Map(numbering.nums);
    this.abstracts = new Map(numbering.abstracts);
    this.next = Math.max(0, ...numbering.nums.keys(), ...[...numbering.abstracts.keys()].map((id) => Number.parseInt(id, 10) || 0));
  }

  private definitionOf(numId: number): string {
    return levelsOf({ ...this.numbering, nums: this.nums }, this.sheet, this.nums.get(numId)?.abstract ?? "");
  }

  private read(how: Reading): Numbering {
    if (how === "once") return { nums: this.nums, abstracts: this.abstracts, links: this.numbering.links };
    const nums = new Map(
      [...this.nums].map(([id, num]) => {
        if (![...num.overrides.values()].some((o) => o.start !== null)) return [id, num] as const;
        const levels = this.abstracts.get(this.definitionOf(id));
        const overrides = [...num.overrides].map(([ilvl, o]) => {
          const level = o.level ?? levels?.get(ilvl) ?? null;
          return [ilvl, { ...o, level: level === null || o.start === null ? o.level : { ...level, start: o.start } }] as const;
        });
        return [id, { ...num, overrides: new Map(overrides) }] as const;
      }),
    );
    return { nums, abstracts: this.abstracts, links: this.numbering.links };
  }

  /** The definition's levels start where these counts are, and so do those that the list sets over them. */
  private define(definition: string, numId: number, starts: Starts): void {
    const levels = this.abstracts.get(definition);
    const num = this.nums.get(numId);
    if (levels === undefined || num === undefined) return;
    this.abstracts.set(definition, new Map([...levels].map(([ilvl, l]) => [ilvl, { ...l, start: starts.get(ilvl) ?? l.start }] as const)));
    this.definitions.set(definition, starts);
    const own = new Map([...starts].filter(([ilvl]) => num.overrides.has(ilvl)));
    if (own.size > 0) this.startAt(numId, own);
  }

  private startAt(numId: number, starts: Starts): void {
    const num = this.nums.get(numId);
    if (num === undefined) return;
    const overrides = new Map(num.overrides);
    for (const [ilvl, start] of starts) {
      const level = overrides.get(ilvl)?.level ?? null;
      overrides.set(ilvl, { level: level === null ? null : { ...level, start }, start });
    }
    this.nums.set(numId, { ...num, overrides });
    this.starts.set(numId, starts);
  }

  private another(numId: number, starts: Starts): number | null {
    const from = this.more.find((x) => x.numId === numId)?.from ?? numId;
    const num = this.numbering.nums.get(from);
    const copyOf = levelsOf(this.numbering, this.sheet, num?.abstract ?? "");
    const levels = this.numbering.abstracts.get(copyOf);
    if (num === undefined || levels === undefined) return null;
    this.next += 1;
    const [id, abstract] = [this.next, `${this.next}`];
    this.abstracts.set(abstract, levels);
    // The list's own levels come along, and their starts are the new definition's to say.
    const overrides = new Map([...num.overrides].flatMap(([ilvl, o]) => (o.level === null ? [] : [[ilvl, { start: null, level: o.level }] as const])));
    this.nums.set(id, { abstract, overrides });
    this.more.push({ numId: id, from, abstract, copyOf });
    this.define(abstract, id, starts);
    return id;
  }

  /** The items of one story, whose numbers go on from no other story's: by element, the new list each is of. */
  story(items: readonly CutItem[]): Map<number, number> {
    let numberings = READINGS.map((how) => this.read(how));
    let counters = numberings.map((x) => new ListCounter(x, this.sheet));
    const changed = (): void => {
      numberings = READINGS.map((how) => this.read(how));
      counters = counters.map((c, k) => c.copy(numberings[k]));
    };
    const list = new Map<number, number>();
    const out = new Map<number, number>();
    for (const { el, listId, level, label, counts } of items) {
      const tried = (id: number): { readonly shows: boolean; readonly counts: boolean; readonly then: ListCounter[] } => {
        const then = counters.map((c) => c.copy());
        const read = then.map((c) => c.next(id, level, null));
        const same = read.every((x) => x?.counts.join() === counts.join());
        // A label whose words hang on a language is told by its counts.
        return { shows: same || (label !== null && read.every((x) => x?.label === label)), counts: same, then };
      };
      let id = list.get(listId) ?? listId;
      const definition = this.definitionOf(id);
      let now = tried(id);
      const own = this.nums.get(id);
      if (!now.counts && !this.used.has(definition)) {
        this.define(definition, id, upTo(counts));
        changed();
        now = tried(id);
      } else if (!now.counts && !this.used.has(id)) {
        this.startAt(id, new Map([[level, counts[level] ?? 1]]));
        changed();
        now = tried(id);
        if (!now.shows && own !== undefined) {
          this.nums.set(id, own);
          this.starts.delete(id);
          changed();
        }
      }
      if (!now.shows) {
        const more = this.another(id, upTo(counts));
        if (more !== null) {
          changed();
          list.set(listId, more);
          id = more;
          now = tried(id);
        }
      }
      this.used.add(id).add(this.definitionOf(id));
      if (id !== listId) out.set(el, id);
      counters = now.then;
    }
    return out;
  }
}
