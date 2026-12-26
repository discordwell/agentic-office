// Slide numbers that are typed on a deck's slides, "4 / 7" at the foot or "Loads ..... 4" in the agenda, and that a
// change left as they were while the slides moved on: a program writes them once, and nothing counts them anew.
import { bodyLines, bodyWords, cut, every, listed, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { slidesOf } from "./said-once.ts";

/** Slides from which on a deck is one that types its numbers, and the share of the typed ones that count its slides. */
const FEW = 3;
const MOST = 0.8;
/** The share of a slide's height at its head and its foot where a number counts the slides. */
const EDGE = 0.15;

interface Typed {
  readonly slide: number;
  readonly text: string;
  readonly n: number;
  /** The "7" of "4 / 7"; null where it stands alone. */
  readonly of: number | null;
}
const COUNT = /^(?:(?:slide|page|folie|seite|diapositive?|dia)\s*)?(\d{1,3})(?:\s*(?:\/|of|von|sur|de|av|af|van)\s*(\d{1,3}))?$/iu;

/** The number typed at the head or the foot of each slide. */
const typedOn = ({ deck }: DeckRead): Typed[] =>
  deck.slides.flatMap((s, k) => {
    const at = every(s.pieces).flatMap((p): Typed[] => {
      const middle = (p.box.y + p.box.h / 2) / deck.size.cy;
      const m = p.hidden || p.text === null || (middle > EDGE && middle < 1 - EDGE) || p.text.paragraphs.some((x) => x.runs.some((r) => r.kind === "field")) ? null : COUNT.exec(bodyWords(p.text));
      return m === null ? [] : [{ slide: k + 1, text: m[0], n: Number(m[1]), of: m[2] === undefined ? null : Number(m[2]) }];
    });
    return at.slice(0, 1);
  });

/** The value most of them have, where that is nearly all. */
function common(values: readonly number[]): number | null {
  const [first] = [...Map.groupBy(values, (v) => v)].toSorted((a, b) => b[1].length - a[1].length);
  return first !== undefined && first[1].length >= FEW && first[1].length >= MOST * values.length ? first[0] : null;
}

function feetBehind(was: DeckRead, now: DeckRead): Finding[] {
  const [old, typed] = [typedOn(was), typedOn(now)];
  const [by, over] = [common(old.map((t) => t.slide - t.n)), common(old.flatMap((t) => (t.of === null ? [] : [was.deck.slides.length - t.of])))];
  if (by === null) return [];
  const count = now.deck.slides.length;
  const wrong = typed.filter((t) => t.slide - t.n !== by || (t.of !== null && over !== null && count - t.of !== over));
  const [first] = wrong;
  if (first === undefined) return [];
  const isNumber = first.slide - first.n !== by;
  return [
    {
      key: `typed numbers feet ${wrong.map((t) => `${t.slide} ${t.text}`).join("|")}`,
      at: slidesOf(wrong.map((t) => ({ key: "", slide: t.slide }))),
      seen: `${wrong.length === 1 ? "the slide's number is typed and is that" : "their numbers are typed and are those"} of the deck as it was: slide ${first.slide} says "${first.text}"${isNumber ? "" : `, and the deck has ${count} slides`}`,
      fix: `${wrong.length === 1 ? "Type its own there" : "Type each anew"}${wrong.some((t) => t.of !== null) ? `, with the count of the slides${wrong.length === 1 ? "" : " where it is given"}` : ""}`,
      rank: 1,
    },
  ];
}

const flat = (t: string): string => t.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();
interface Entry {
  readonly name: string;
  readonly n: number;
  readonly text: string;
}
const ENTRY = /^(.*\p{L}.*?)[\s.…·_–—|-]*[\s.…·_|(](?:(?:slide|page|p\.?|folie|seite|diapositive?|dia)\s*)?(\d{1,3})\)?$/iu;
/** The lines of a slide, and the rows of its tables, that end in a number. */
const entriesOn = (s: SlideModel): Entry[] =>
  every(s.pieces)
    .flatMap((p) => [...bodyLines(p.text), ...(p.table?.rows ?? []).map((r) => r.cells.map((c) => bodyWords(c.text)).filter((t) => t !== "").join(" | "))])
    .flatMap((text): Entry[] => {
      const m = ENTRY.exec(text);
      return m === null ? [] : [{ name: flat(m[1] ?? ""), n: Number(m[2]), text }];
    });

/** The one slide, from 1, but for `but`, that has these words as a box of its own; null for none or several. */
function homeOf({ deck }: DeckRead, but: SlideModel): (name: string) => number | null {
  const homes = new Map<string, number[]>();
  deck.slides.forEach((s, k) => {
    if (s !== but) for (const words of new Set(every(s.pieces).flatMap((p) => (p.text === null || p.hidden ? [] : [flat(bodyWords(p.text))])))) homes.set(words, [...(homes.get(words) ?? []), k + 1]);
  });
  return (name) => {
    const at = homes.get(name) ?? [];
    return at.length === 1 ? (at[0] ?? null) : null;
  };
}

function agendaBehind(was: DeckRead, now: DeckRead): Finding[] {
  // The old deck's agendas: what a slide's entries say, and how far their numbers are from the slides they name.
  const agendas = was.deck.slides.flatMap((s) => {
    const home = homeOf(was, s);
    const told = entriesOn(s).flatMap((e) => {
      const at = home(e.name);
      return at === null ? [] : [{ name: e.name, by: at - e.n }];
    });
    const by = common(told.map((t) => t.by));
    return by === null ? [] : [{ by, names: new Set(told.map((t) => t.name)) }];
  });
  if (agendas.length === 0) return [];
  return now.deck.slides.flatMap((s, k): Finding[] => {
    const entries = entriesOn(s);
    const own = agendas.find((a) => entries.filter((e) => a.names.has(e.name)).length * 2 > a.names.size);
    if (own === undefined) return [];
    const home = homeOf(now, s);
    const wrong = entries.flatMap((e) => {
      const at = home(e.name);
      return at === null || at - e.n === own.by ? [] : [{ ...e, at }];
    });
    const [first] = wrong;
    if (first === undefined) return [];
    const more = wrong.length - 1;
    return [
      {
        key: `typed numbers agenda ${wrong.map((e) => e.text).join("|")}`,
        at: `slide ${k + 1}`,
        seen: `${listed([`"${cut(first.text)}" names slide ${first.at} now`, ...(more > 0 ? [`${more} more ${more === 1 ? "line has" : "lines have"} the number of a slide as it was`] : [])])}`,
        fix: "Type the numbers of the slides as they stand now",
        rank: 1,
      },
    ];
  });
}

export const typedNumbers = ({ was, now }: DeckLook): Finding[] => (was === null ? [] : [...feetBehind(was, now), ...agendaBehind(was, now)]);
