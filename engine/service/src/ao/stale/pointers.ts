// References typed as words, "clause 7", "rules 1 to 10", whose numbers a save moved: the clause that was 7 is 8 now,
// or is gone, and the words still say 7. Certain where one numbered place alone had that number before; a reference to
// another document, "section 21 of the Housing Act", is none of the file's.
import {
  AFTER_ANOTHER,
  ELSEWHERE,
  ITEMS,
  JOINED,
  NO_UNIT,
  NUMBER,
  PARTS,
  typedNumber,
} from "../../folder/docx/diff/pointer-words.ts";
import type { Place } from "./places.ts";

const SLIDES = "slides?|folien?|diapositiv(?:es?|as?)|lysbilder?|slajd(?:y|u|zie)?";
const REFERENCE = new RegExp(
  `(?<!\\p{L})(?:(?<part>${PARTS})|(?<item>${ITEMS})|(?<slide>${SLIDES}))[ \\u00a0](?<numbers>${NUMBER}(?:(?:${JOINED})${NUMBER})*)${NO_UNIT}`,
  "giu",
);
interface Reference {
  readonly text: string;
  readonly at: number;
  readonly of: "part" | "item" | "slide";
  readonly numbers: readonly string[];
}

const numbersIn = (s: string): string[] => s.match(/\d+(?:\.\d+)*/gu) ?? [];

/** A date's year before a comma, as a paper is named by its day: "the minutes of 9.3.2026, item 4". */
const DATED = /\d{4}\)?, ?$/u;
/** Words before which a sentence starts: "Otherwise, clause 3 holds" names no paper. */
const STARTS = /(?:^|[.!?:;]\s+|\n)$/u;

/** Whether what stands before a reference names another paper; in a note any name does, as a note cites. */
function citedIn(before: string, kind: Place["kind"]): boolean {
  const name = AFTER_ANOTHER.exec(before);
  return DATED.test(before) || (name !== null && (kind === "aside" || !STARTS.test(before.slice(0, name.index))));
}

function referencesIn({ text, kind }: Place): Reference[] {
  return [...text.matchAll(REFERENCE)].flatMap((m): Reference[] =>
    ELSEWHERE.test(text.slice(m.index + m[0].length)) || citedIn(text.slice(0, m.index), kind)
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
}

const slideOf = (p: Place): string | null => (p.slide === undefined ? null : String(p.slide));
/** A place's number: the one Word counts, or one typed before a heading's or a paragraph's words. */
const numberOf = (p: Place): string | null =>
  p.kind === "row" || p.kind === "running" || p.kind === "unseen"
    ? null
    : (p.mark ?? typedNumber(p.text));

/** The one place that stands under the number; a heading where a list has the same number, and for a section always. */
function targetOf(number: string, of: Reference["of"], places: readonly Place[]): Place | null {
  if (of === "slide") return places.find((p) => slideOf(p) === number) ?? null;
  const all = places.filter((p) => numberOf(p) === number);
  const heads = all.filter((p) => p.kind === "head");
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

/**
 * Each typed reference whose number named another place before the save, `before` and `after` the file's places; none of
 * a place in `known`.
 */
export function astrayIn(
  before: readonly Place[],
  after: readonly Place[],
  known: ReadonlySet<string> = new Set(),
): Astray[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const by = [numberOf, slideOf];
  const moved = before.some((p) => by.some((n) => n(p) !== null && n(now.get(p.id) ?? p) !== n(p)));
  const gone = before.some((p) => by.some((n) => n(p) !== null) && !now.has(p.id));
  if (!moved && !gone) return [];
  const had = new Map(before.map((p) => [p.id, p]));
  return after.flatMap((p): Astray[] => {
    const was = had.get(p.id);
    if (was === undefined || known.has(p.id)) return [];
    const [olds, refs] = [referencesIn(was), referencesIn(p)];
    // A reference the save wrote anew is the writer's; the same words in the same order are as they were.
    if (olds.map((r) => r.text).join("|") !== refs.map((r) => r.text).join("|")) return [];
    return refs.flatMap((r): Astray[] => {
      const targets = r.numbers.map((n) => ({ n, target: targetOf(n, r.of, before) }));
      const lost = targets.find((t) => t.target !== null && !now.has(t.target.id))?.target;
      if (lost !== undefined && lost !== null)
        return [{ place: p, at: r.at, text: r.text, now: null, named: lost.text }];
      const next = new Map(
        targets.flatMap(({ n, target }) => {
          const to = target === null ? undefined : now.get(target.id);
          const number = to === undefined ? null : r.of === "slide" ? slideOf(to) : numberOf(to);
          return number === null || number === n ? [] : [[n, number] as const];
        }),
      );
      if (next.size === 0) return [];
      const named = targets.find((t) => next.has(t.n))?.target?.text ?? "";
      const write = r.text.replace(/\d+(?:\.\d+)*/gu, (n) => next.get(n) ?? n);
      return [{ place: p, at: r.at, text: r.text, now: write, named }];
    });
  });
}
