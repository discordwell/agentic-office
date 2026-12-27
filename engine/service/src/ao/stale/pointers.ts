// References typed as words, "clause 7", "rules 1 to 10", whose numbers a save moved: the clause that was 7 is 8 now,
// or is gone, and the words still say 7. "Figure 2" likewise, where the captions count themselves and one was put in
// before it. Certain where one numbered place alone had that number before; a reference to another document, "section 21
// of the Housing Act", is none of the file's.
import {
  anotherBefore,
  ELSEWHERE,
  ITEMS,
  JOINED,
  NO_UNIT,
  NUMBER,
  OF_ANOTHER,
  PARTS,
  typedNumber,
} from "../../folder/docx/diff/pointer-words.ts";
import { stem, tells } from "./figures.ts";
import { isCaptionLabel, labelledAs, namingsIn, PLAIN, unlabelled, type Naming } from "./labelled.ts";
import { leadsStill, partsBy, type Parts } from "./leads-still.ts";
import type { Place } from "./places.ts";
import { rangeNow } from "./ranges.ts";

const SLIDES = "slides?|folien?|diapositiv(?:es?|as?)|lysbilder?|slajd(?:y|u|zie)?";
const REFERENCE = new RegExp(
  `(?<!\\p{L})(?:(?<part>${PARTS})|(?<item>${ITEMS})|(?<slide>${SLIDES}))[ \\u00a0](?<numbers>${NUMBER}(?:(?:${JOINED})${NUMBER})*)${NO_UNIT}`,
  "giu",
);
interface Reference {
  readonly text: string;
  readonly at: number;
  /** "caption": with its label. */
  readonly of: "part" | "item" | "slide" | { readonly caption: string };
  readonly numbers: readonly string[];
}

type Labels = ReadonlyMap<string, Naming>;
const numbersIn = (s: string, number = PLAIN): string[] => s.match(number) ?? [];

/** "Figure 2", "Figures 2 and 3", "Appendix B": captions and parts named by their label. */
function labelsNamed({ text, kind }: Place, labels: Labels): Reference[] {
  return [...labels].flatMap(([label, { words, number, one, flags }]) => {
    const named = new RegExp(`(?<!\\p{L})${words}[ \\u00a0](?<numbers>${one}(?:(?:${JOINED})${one})*)${NO_UNIT}`, flags);
    return [...text.matchAll(named)].flatMap((m): Reference[] => {
      const [before, after] = [text.slice(0, m.index), text.slice(m.index + m[0].length)];
      // A caption typed as words, or its line in a list of figures.
      const own = before.trim() === "" && !/^,? \p{Ll}/u.test(after);
      const another = ELSEWHERE.test(after) || OF_ANOTHER.test(after) || citedIn(before, m[0], kind);
      return own || another ? [] : [{ text: m[0], at: m.index, of: { caption: label }, numbers: numbersIn(m.groups?.["numbers"] ?? "", number) }];
    });
  });
}

/** A date's year before a comma, as a paper is named by its day: "the minutes of 9.3.2026, item 4". */
const DATED = /\d{4}\)?, ?$/u;
/** Words before which a sentence starts: "Otherwise, clause 3 holds" names no paper. */
const STARTS = /(?:^|[.!?:;]\s+|\n)$/u;

/** Whether what stands before a reference names another paper; in a note any name does, as a note cites. */
function citedIn(before: string, reference: string, kind: Place["kind"]): boolean {
  const name = anotherBefore(before, reference);
  return DATED.test(before) || (name !== null && (kind === "aside" || !STARTS.test(before.slice(0, name.index))));
}

function referencesIn(place: Place, labels: Labels): Reference[] {
  const { text, kind } = place;
  const items = [...text.matchAll(REFERENCE)].flatMap((m): Reference[] =>
    ELSEWHERE.test(text.slice(m.index + m[0].length)) || citedIn(text.slice(0, m.index), m[0], kind)
      ? []
      : [
          {
            text: m[0],
            at: m.index,
            of: m.groups?.["slide"] !== undefined ? "slide" : m.groups?.["part"] !== undefined ? "part" : "item",
            numbers: numbersIn(m.groups?.["numbers"] ?? ""),
          },
        ],
  );
  return [...items, ...labelsNamed(place, labels)];
}

const slideOf = (p: Place): string | null => (p.slide === undefined ? null : String(p.slide));
/** A place's number: the one Word counts, or one typed before a heading's or a paragraph's words. */
const numberOf = (p: Place): string | null =>
  p.kind === "row" || p.kind === "running" || p.kind === "unseen"
    ? null
    : (p.mark ?? typedNumber(p.text));

const labelOf = (p: Place): string | null => labelledAs(p)?.number ?? null;
const numberAs = (of: Reference["of"]): ((p: Place) => string | null) => (typeof of === "object" ? labelOf : of === "slide" ? slideOf : numberOf);

/** The one place that stands under the number; a heading where a list has the same number, and for a section always. */
function targetOf(number: string, of: Reference["of"], places: readonly Place[]): Place | null {
  if (of === "slide") return places.find((p) => slideOf(p) === number) ?? null;
  if (typeof of === "object") {
    const labelled = places.filter((p) => { const c = labelledAs(p); return c?.label === of.caption && c.number === number; });
    const heads = labelled.filter((p) => p.kind === "head");
    const [one, ...more] = heads.length > 0 ? heads : labelled;
    return one === undefined || more.length > 0 ? null : one;
  }
  const all = places.filter((p) => numberOf(p) === number);
  const styled = all.filter((p) => p.kind === "head");
  const heads = styled.length > 0 ? styled : all.filter((p) => p.byHand === true);
  const [one, ...more] = of === "part" || heads.length > 0 ? heads : all;
  return one === undefined || more.length > 0 ? null : one;
}

export interface Astray {
  readonly place: Place;
  readonly at: number;
  /** The reference as it stands. */
  readonly text: string;
  /** With the numbers of now; null where what it names is gone. */
  readonly now: string | null;
  /** The first words of what it named. */
  readonly named: string;
}

/** What tells that a reference whose number named `target` leads its reader right by that number still. */
function leadsBy(before: readonly Place[], after: readonly Place[]): (citing: Place, r: Reference, n: string, target: Place) => ReturnType<typeof leadsStill> {
  const found = new Map<string, Record<"was" | "now", Parts>>();
  const partsFor = (of: Reference["of"]): Record<"was" | "now", Parts> => {
    const key = typeof of === "object" ? of.caption : ` ${of}`;
    const known = found.get(key) ?? { was: partsBy(before, numberAs(of)), now: partsBy(after, numberAs(of)) };
    found.set(key, known);
    return known;
  };
  return (citing, { of, at, text }, n, target) => {
    const { was, now } = partsFor(of);
    const id = targetOf(n, of, after)?.id ?? "";
    const [old, here] = [was.get(target.id), now.get(id)];
    return old === undefined || here === undefined ? null : leadsStill({ citing, at, text }, { was: old, here, isNew: !was.has(id), there: now.get(target.id), parts: now });
  };
}

const tellingIn = (text: string): Set<string> => new Set((text.match(/\p{L}{3,}/gu) ?? []).filter(tells).map(stem));
/**
 * Whether the file still says what "Option B" is, "Option B: the long jetty", with a word of what the heading that went
 * said: over a table's column, on another slide or in the reference itself. A caption is where its figure stands alone.
 */
function isSaidStill(after: readonly Place[], { of }: Reference, n: string, target: Place): boolean {
  if (typeof of !== "object" || isCaptionLabel(of.caption)) return false;
  const said = new RegExp(`(?<![\\p{L}\\d])${of.caption}[ \\u00a0]${n.replaceAll(".", "\\.")}\\s*[:–—(-]\\s*(?<words>[^|]{3,120})`, "gu");
  const named = tellingIn(unlabelled(target));
  return after.some((p) => p.kind !== "unseen" && p.kind !== "aside" && [...p.text.matchAll(said)].some((m) => [...tellingIn(m.groups?.["words"] ?? "")].some((w) => named.has(w))));
}

/**
 * Each typed reference whose number named another place before the save, `before` and `after` the file's places; none of
 * a place in `known`, and none that leads right still.
 */
export function astrayIn(
  before: readonly Place[],
  after: readonly Place[],
  known: ReadonlySet<string> = new Set(),
): Astray[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const by = [numberOf, slideOf, labelOf];
  const moved = before.some((p) => by.some((n) => n(p) !== null && n(now.get(p.id) ?? p) !== n(p)));
  const gone = before.some((p) => by.some((n) => n(p) !== null) && !now.has(p.id));
  if (!moved && !gone) return [];
  const had = new Map(before.map((p) => [p.id, p]));
  const labels = namingsIn(before);
  const leads = leadsBy(before, after);
  const rangeOf = ({ text, of, numbers }: Reference): string | null => {
    if (numbers.length !== 2) return null;
    const number = numberAs(of);
    const isNow = (n: number): number | "gone" | null => {
      const target = targetOf(String(n), of, before);
      if (target === null) return null;
      const to = now.get(target.id);
      const is = to === undefined ? "gone" : Number(number(to) ?? n);
      return Number.isInteger(is) || is === "gone" ? is : null;
    };
    const isNew = (n: number): boolean => {
      const target = targetOf(String(n), of, after);
      return target !== null && !had.has(target.id);
    };
    return rangeNow(text, isNow, isNew);
  };
  return after.flatMap((p): Astray[] => {
    const was = had.get(p.id);
    if (was === undefined || known.has(p.id)) return [];
    const [olds, refs] = [referencesIn(was, labels), referencesIn(p, labels)];
    // A reference the save wrote anew is the writer's; the same words in the same order are as they were.
    if (olds.map((r) => r.text).join("|") !== refs.map((r) => r.text).join("|")) return [];
    const cited = refs.flatMap((r) => {
      const range = rangeOf(r);
      if (range === r.text) return [];
      const numbers = r.numbers.map((n) => {
        const target = targetOf(n, r.of, before);
        const to = target === null ? undefined : now.get(target.id);
        const stands = target === null || (to === undefined ? isSaidStill(after, r, n, target) : [n, null].includes(numberAs(r.of)(to)));
        return { n, target, stands, right: stands ? null : leads(p, r, n, target) };
      });
      return [{ r, range, numbers }];
    });
    const sure = cited.some((c) => c.numbers.some((x) => !x.stands && x.right === null));
    return cited.flatMap(({ r, range, numbers }): Astray[] => {
      const targets = numbers.filter((x) => x.right === null || (sure && x.right === "words"));
      const lost = targets.find((t) => !t.stands && t.target !== null && !now.has(t.target.id))?.target;
      if (lost !== undefined && lost !== null)
        return [{ place: p, at: r.at, text: r.text, now: null, named: unlabelled(lost) }];
      const next = new Map(
        targets.flatMap(({ n, target }) => {
          const to = target === null ? undefined : now.get(target.id);
          const number = to === undefined ? null : numberAs(r.of)(to);
          return number === null || number === n ? [] : [[n, number] as const];
        }),
      );
      if (next.size === 0) return [];
      const named = targets.find((t) => next.has(t.n))?.target;
      const write = range ?? r.text.replace(typeof r.of === "object" ? (labels.get(r.of.caption)?.number ?? PLAIN) : PLAIN, (n) => next.get(n) ?? n);
      return [{ place: p, at: r.at, text: r.text, now: write, named: named === undefined || named === null ? "" : unlabelled(named) }];
    });
  });
}
