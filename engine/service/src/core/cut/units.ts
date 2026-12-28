// What a cut takes of a story: each paragraph, table, content control or note whole, for a line that shows it or a part of
// it. A row brings its table, whose other rows give it its columns, its head and its merged cells. A paragraph or table
// that a tracked change strikes whole is on no line of its own; it goes with the line that lists its change, the next
// one, or the last.
import type { StoryView } from "../projection/index.ts";
import { child, children, type Named } from "../wml/index.ts";

export interface Unit {
  readonly el: number;
  /** The struck paragraphs or tables beside it that go with it, in their order. */
  readonly beside: readonly number[];
}

/** The outermost paragraph or table an element stands in, or the element. */
export function wholeOf(n: Named, el: number): number {
  let whole = el;
  for (let at = el; at >= 0; at = n.t.parent[at] ?? -1) if (n.name[at] === "w:p" || n.name[at] === "w:tbl") whole = at;
  return whole;
}

const END = (n: Named, el: number): number => n.t.pair[el] ?? el;

export class Units {
  private readonly n: Named;
  /** The elements that blocks show, in order. */
  private readonly order: readonly number[];
  private readonly siblings = new Map<number, readonly number[]>();
  private readonly taken = new Map<number, Unit>();

  constructor(n: Named, view: StoryView) {
    this.n = n;
    this.order = view.blocks
      .map(({ source: s }) => (s.k === "tbl" ? s.table.at : s.k === "row" ? s.row.at : s.k === "sdt" ? s.sdt.at : s.para.at))
      .sort((a, b) => a - b);
  }

  /** The unit of an element, taken; the same one for each of its elements. */
  take(el: number): Unit {
    const whole = wholeOf(this.n, el);
    const had = this.taken.get(whole);
    if (had !== undefined) return had;
    const unit = { el: whole, beside: this.struckBeside(whole) };
    this.taken.set(whole, unit);
    return unit;
  }

  private besideOf(el: number): readonly number[] {
    const parent = this.n.t.parent[el] ?? -1;
    const all = this.siblings.get(parent) ?? children(this.n, parent).filter((c) => ["w:p", "w:tbl", "w:sdt"].includes(this.n.name[c] ?? ""));
    this.siblings.set(parent, all);
    return all;
  }

  /** Whether a block shows the element, or anything in it. */
  private showsIn(el: number): boolean {
    let [lo, hi] = [0, this.order.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((this.order[mid] ?? 0) < el) lo = mid + 1;
      else hi = mid;
    }
    return (this.order[lo] ?? Number.POSITIVE_INFINITY) <= END(this.n, el);
  }

  private struckBeside(el: number): number[] {
    const all = this.besideOf(el);
    const at = all.indexOf(el);
    const struck = (c: number): boolean => !this.showsIn(c);
    const from = all.slice(0, Math.max(0, at)).findLastIndex((c) => !struck(c)) + 1;
    const after = at < 0 ? [] : all.slice(at + 1);
    return [...all.slice(from, Math.max(from, at)), ...(after.every(struck) ? after : [])];
  }

  /** Every unit taken, in the order of the story, without those that another one holds. */
  all(): Unit[] {
    let end = -1;
    return [...this.taken.values()]
      .sort((a, b) => a.el - b.el)
      .filter((u) => {
        if (u.el < end) return false;
        end = END(this.n, u.el);
        return true;
      });
  }
}

/** The elements of units, in their order, each once. */
export const elementsOf = (units: readonly Unit[]): number[] => [...new Set(units.flatMap((u) => [u.el, ...u.beside]))].sort((a, b) => a - b);

/** The properties of an element that holds units, which a cut keeps with any of them. */
const PROPERTIES = new Set(["w:sdtPr", "w:sdtEndPr", "w:customXmlPr"]);
export const isProperty = (name: string): boolean => PROPERTIES.has(name);

/** What `make` makes of a part, once for as long as the part is held: no document is changed in place. */
export function oncePerPart<T extends object>(make: (n: Named) => T): (n: Named) => T {
  const had = new WeakMap<Named, T>();
  return (n) => {
    const made = had.get(n) ?? make(n);
    had.set(n, made);
    return made;
  };
}

/** The number of `w:p` elements of a part before each of its tokens, and before its end. */
export const paragraphsBefore: (n: Named) => Int32Array = oncePerPart((n) => {
  const before = new Int32Array(n.t.count + 1);
  for (let i = 0; i < n.t.count; i++) before[i + 1] = (before[i] ?? 0) + (n.name[i] === "w:p" ? 1 : 0);
  return before;
});

/** How many paragraphs an element has in it, itself counted. */
export const paragraphsIn = (n: Named, el: number): number => (paragraphsBefore(n)[END(n, el) + 1] ?? 0) - (paragraphsBefore(n)[el] ?? 0);

/** The paragraph of a part by its number; -1 for none. */
export function paragraphAt(n: Named, number: number): number {
  const before = paragraphsBefore(n);
  let [lo, hi] = [0, n.t.count];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((before[mid + 1] ?? 0) > number) hi = mid;
    else lo = mid + 1;
  }
  return number < 0 || lo >= n.t.count ? -1 : lo;
}

/** The note that holds an element of the notes' part; -1 for none. */
export function noteRound(n: Named, el: number): number {
  let at = el;
  while (at >= 0 && n.name[at] !== "w:footnote" && n.name[at] !== "w:endnote") at = n.t.parent[at] ?? -1;
  return at;
}

export const bodyOf = (n: Named): number => child(n, n.t.root, "w:body");
