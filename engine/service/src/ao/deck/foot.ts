// deck.md's lines of the deck's foot, `footer:` and `slide numbers:`: the words the slides' footers show and which
// slides show their number, each with the slides it leaves out in brackets, as facts; and those lines read back, the
// facts told from what the line asks.
import type { DeckProjection } from "@agentic-office/contracts";
import { DECK_NUMBERS, type DeckNumbers } from "@agentic-office/types";
import { oneLine } from "./render.ts";

/** The key of deck.md's footer line: the words of the footers the slides show and of a new slide's. */
export const FOOTER_KEY = "footer";
/** The key of deck.md's last property line: which slides show their number. */
export const NUMBERS_KEY = "slide numbers";

type FootType = "ftr" | "sldNum";

/** "2-5, 7" */
export function ranges(ns: readonly number[]): string {
  const out: [number, number][] = [];
  for (const n of ns) {
    const last = out.at(-1);
    if (last !== undefined && last[1] + 1 === n) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, b]) => (a === b ? String(a) : `${a}-${b}`)).join(", ");
}

const slides = (ns: readonly number[]): string => `slide${ns.length === 1 ? "" : "s"} ${ranges(ns)}`;

/** "slide 1 is a title slide", "slides 1, 6 are title slides"; "" for none. */
export const titleSlides = (ns: readonly number[]): string =>
  ns.length === 0 ? "" : `${slides(ns)} ${ns.length === 1 ? "is a title slide" : "are title slides"}`;

/** The slides that show a place, and those that do not, the title slides apart. */
export interface Foot {
  readonly on: readonly number[];
  /** The slides without it that are no title slide. */
  readonly lacking: readonly number[];
  /** The title slides without it. */
  readonly titles: readonly number[];
}

export function footOf(x: DeckProjection, type: FootType): Foot {
  const title = new Set(x.header.foot?.titles ?? []);
  const has = new Set(
    x.slides
      .filter((s) => s.pieces.some((p) => p.file.placeholder?.type === type))
      .map((s) => s.number),
  );
  const off = x.slides.map((s) => s.number).filter((n) => !has.has(n));
  return {
    on: [...has],
    lacking: off.filter((n) => !title.has(n)),
    titles: off.filter((n) => title.has(n)),
  };
}

/** The footer most of the slides show; else the one a slide made from the layouts shows, or "". */
function footerOf(x: DeckProjection): string {
  const counts = new Map<string, number>();
  for (const s of x.slides)
    for (const p of s.pieces)
      if (p.file.placeholder?.type === "ftr") {
        const text = oneLine(p.units.flatMap((u) => u.paragraphs.map((q) => q.text)).join(" "));
        if (text !== "") counts.set(text, (counts.get(text) ?? 0) + 1);
      }
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? oneLine(x.header.footer ?? "");
}

/** The slides the footer's words are not on, title slides apart; "" where they are on every one. */
function footerFact(x: DeckProjection): string {
  const { on, lacking } = footOf(x, "ftr");
  if (on.length > 0) return lacking.length === 0 ? "" : ` (not on ${slides(lacking)})`;
  return lacking.length === 0 && x.header.foot?.next.includes("footer") === true
    ? ""
    : " (on no slide yet)";
}

function numbersOf(x: DeckProjection): string {
  const { on, lacking, titles } = footOf(x, "sldNum");
  const left = titleSlides(titles);
  const facts = (...of: readonly string[]): string => {
    const said = of.filter((f) => f !== "").join("; ");
    return said === "" ? "" : ` (${said})`;
  };
  if (on.length === 0)
    return lacking.length === 0 && x.header.foot?.next.includes("slide number") === true
      ? `on${facts(left)}`
      : "off";
  if (lacking.length > 0) return `on ${slides(on)}${facts(`off on ${ranges(lacking)}`, left)}`;
  const titled = on.some((n) => x.header.foot?.titles.includes(n) === true);
  if (!titled) return `on${facts(slides(on), left)}`;
  return titles.length === 0 ? `on, title slides too${facts(slides(on))}` : `on ${slides(on)}${facts(left)}`;
}

/** deck.md's two lines of the deck's foot. */
export function footLines(x: DeckProjection): string[] {
  const words = footerOf(x);
  return [
    `${FOOTER_KEY}: ${words}${words === "" ? "" : footerFact(x)}`,
    `${NUMBERS_KEY}: ${numbersOf(x)}`,
  ];
}

const FOOTER_FACT = / \((?:on no slide yet|not on slides? \d[\d, -]*)\)$/u;

/** A footer line's words, without the fact deck.md gives after them. */
export const footerSaid = (value: string): string => value.replace(FOOTER_FACT, "");

const NUMBERS = /^([^()]*?)\s*(?:\(([^()]*)\))?$/u;

/**
 * What a changed `slide numbers:` line asks: one of deck.md's three forms, alone or with the facts of the line before,
 * `was`; null for any other text, a changed fact among them.
 */
export function numbersAsked(value: string, was: string): DeckNumbers | null {
  const [, form = "", fact] = NUMBERS.exec(value.trim()) ?? [];
  if (fact !== undefined && fact !== NUMBERS.exec(was.trim())?.[2]) return null;
  return DECK_NUMBERS.find((n) => n === form.toLowerCase()) ?? null;
}
