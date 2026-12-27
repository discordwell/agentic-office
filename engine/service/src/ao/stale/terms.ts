// The terms that a contract defines, '"Quay Day" means a day on which …' or '(the "Mooring")': one whose definition went
// and that the text still uses, one that nothing uses any more since the clause that did was changed, and a new one
// that nothing uses. English alone, whose words stand the same wherever they are used.
import type { Place } from "./places.ts";

export interface Term {
  readonly kind: "undefined" | "unused" | "idle";
  /** Where it is defined, or, of one defined no more, where it is used first. */
  readonly place: Place;
  readonly at: number;
  readonly term: string;
  /** Places that use it, of one defined no more. */
  readonly uses: number;
  /** Whether it stands somewhere in small letters. */
  readonly inSmall: boolean;
}

interface Defined {
  readonly place: Place;
  readonly at: number;
  readonly term: string;
  /** It has a line or a row to itself, and is not said in passing: '… (the "Mooring")'. */
  readonly isOwn: boolean;
}

const SURELY = String.raw`means?|shall mean|will mean|has the meaning|have the meanings?|shall have the meaning`;
const MEANS = String.raw`(?:${SURELY}|refers? to|includes?)(?!\p{L})`;
const NAME = String.raw`\p{Lu}[\p{L}\p{N}'’&/-]*(?:[ \u00A0](?:(?:of|and|the|for|to|in)[ \u00A0])?\p{Lu}[\p{L}\p{N}'’&/-]*){0,4}`;
const QUOTED = new RegExp(String.raw`^[\s*]*["“„](${NAME})["”“]\s*(?:\([^()]*\)\s*)?${MEANS}`, "du");
/** A term without its marks: "Training includes a day afloat" is a sentence like any other. */
const BARE = new RegExp(String.raw`^[\s*]*(${NAME}):?\s+(?:${SURELY})(?!\p{L})`, "du");
const PASSING = new RegExp(String.raw`\((?:(?:the|each|an?|together|collectively|hereinafter|jointly)[ ,]+)*["“„](${NAME})["”“](?:[ ,]+(?:or|and)[ ,]+(?:the )?["“„][^"”“]+["”“])?\)`, "dgu");
const ALONE = new RegExp(String.raw`^\s*["“„]?(${NAME})["”“]?\s*:?\s*$`, "u");

function definedIn(place: Place): Defined[] {
  if (place.kind === "unseen" || place.kind === "head" || place.kind === "aside") return [];
  const [first = "", second = ""] = (place.cells ?? []).filter((c) => c.trim() !== "");
  const row = place.cells === undefined || !new RegExp(String.raw`^\s*${MEANS}`, "u").test(second) ? null : ALONE.exec(first);
  if (row?.[1] !== undefined) return [{ place, at: place.text.indexOf(row[1]), term: row[1], isOwn: true }];
  const own = QUOTED.exec(place.text) ?? BARE.exec(place.text);
  const passing = [...place.text.matchAll(PASSING)].flatMap((m): Defined[] => (m[1] === undefined ? [] : [{ place, at: m.indices?.[1]?.[0] ?? 0, term: m[1], isOwn: false }]));
  return own?.[1] === undefined ? passing : [{ place, at: own.indices?.[1]?.[0] ?? 0, term: own[1], isOwn: true }, ...passing];
}

/** Definitions that make a text one which defines its terms: a sentence of any text may read "Mooring means work". */
const SOME = 3;

const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&").replace(/[ \u00A0]/gu, String.raw`[ \u00A0]`);
/** The term as a text uses it, one or several: "Quay Day", "Quay Days", "Parties". */
const usedAs = (term: string, flags = "u"): RegExp => new RegExp(String.raw`(?<![\p{L}\p{N}])${term.endsWith("y") ? `${escaped(term.slice(0, -1))}(?:ys?|ies)` : `${escaped(term)}(?:e?s)?`}(?![\p{L}\p{N}])`, flags);

/** One of what a term names, as a clause uses it: "each Guest" of "Guests". */
const oneOf = (term: string): string => term.replace(/ies$/u, "y").replace(/(?<!s)s$/u, "");

/** Where a place uses the term, but in what defines it; -1 where it does not. */
function useIn(place: Place, use: RegExp, defined: readonly Defined[]): number {
  if (place.kind === "unseen") return -1;
  const own = defined.filter((d) => d.place.id === place.id);
  if (own.some((d) => d.isOwn)) return -1;
  for (const m of place.text.matchAll(new RegExp(use.source, "gu"))) if (!own.some((d) => d.at === m.index)) return m.index;
  return -1;
}

export function termsAmiss(before: readonly Place[], after: readonly Place[]): Term[] {
  const [had, has] = [before, after].map((ps) => Map.groupBy(ps.flatMap(definedIn), (d) => d.term)) as [Map<string, Defined[]>, Map<string, Defined[]>];
  const count = (all: ReadonlyMap<string, readonly Defined[]>): number => [...all.values()].flat().filter((d) => d.isOwn).length;
  if (Math.max(count(had), count(has)) < SOME) return [];
  const stood = new Set(before.map((p) => p.text));
  const usesOf = (term: string, places: readonly Place[], defined: readonly Defined[]): { readonly place: Place; readonly at: number }[] => {
    const use = usedAs(term);
    return places.flatMap((place) => {
      const at = useIn(place, use, defined);
      return at < 0 ? [] : [{ place, at }];
    });
  };
  const gone = [...had].flatMap(([term, defined]): Term[] => {
    if (has.has(term)) return [];
    const uses = usesOf(term, after, []);
    const [first] = uses;
    // A definition written another way is one still: "Quay Day: a day on which …".
    const still = new RegExp(String.raw`["“„]${escaped(term)}["”“]|^[\s*]*${escaped(term)}\s*[:–—-]`, "u");
    // And so is one in a new sentence of its own: "In this agreement the Slip is the ramp and the Season runs from …".
    const plain = new RegExp(String.raw`^\s*In this \p{L}+,? .*(?<!\p{L})[Tt]he ${escaped(term)}(?!\p{L})`, "u");
    if (first === undefined || after.some((p) => still.test(p.text) || p.cells?.[0]?.trim() === term || (!stood.has(p.text) && plain.test(p.text))) || usesOf(term, before, defined).length === 0) return [];
    return [{ kind: "undefined", ...first, term, uses: uses.length, inSmall: false }];
  });
  // A glossary whose terms stand in other texts uses none of its own.
  const own = [...has].filter(([, defined]) => defined.some((d) => d.isOwn));
  const isUsing = own.filter(([term, defined]) => usesOf(oneOf(term), after, defined).length > 0).length * 2 >= own.length;
  const free = (isUsing ? [...has] : []).flatMap(([term, defined]): Term[] => {
    const [first] = defined;
    if (first === undefined || !defined.every((d) => d.isOwn) || usesOf(oneOf(term), after, defined).length > 0) return [];
    const old = had.get(term);
    if (old !== undefined && usesOf(oneOf(term), before, old).length === 0) return [];
    const small = usedAs(term.toLowerCase());
    const inSmall = after.some((p) => useIn(p, small, defined) >= 0);
    return [{ kind: old === undefined ? "idle" : "unused", place: first.place, at: first.at, term, uses: 0, inSmall }];
  });
  return [...gone, ...free];
}
