// What a save that sets the deck's footer or slide numbers says of them, from the file read back: the slides that show
// each, that a number counts itself, what a slide added later gets, each slide with neither and why, the layouts that
// gained a place, and what the slides show twice: a text box at the foot that holds the footer's words or the slide's
// own number, which the save names and leaves.
import type { DeckProjection, PieceView } from "@agentic-office/contracts";
import {
  footOf,
  oneLine,
  ranges,
  sizeOf,
  titleSlides,
  type Foot,
} from "@agentic-office/service/ao/deck";
import { q, type Change } from "./change.ts";
import type { DeckBase } from "./folder.ts";

/** A text box at a slide's foot. */
interface AtFoot {
  readonly slide: number;
  readonly anchor: string;
  readonly text: string;
}

/** The deck's foot as the file read back shows it. */
export interface FootFacts {
  readonly footer: Foot;
  readonly number: Foot;
  readonly next: readonly ("footer" | "slide number")[];
  /** Each slide's layout, by the slide's number. */
  readonly layouts: ReadonlyMap<number, string>;
  /** The text boxes at the slides' feet. */
  readonly boxes: readonly AtFoot[];
  /** Each slide's own footer: its anchor and words. */
  readonly footers: readonly AtFoot[];
}

const EMU = 914_400;
/** A box whose middle is below this share of the slide's height is at its foot. */
const FOOT_FROM = 0.85;

const wordsOf = (p: PieceView): string =>
  oneLine(p.units.flatMap((u) => u.paragraphs.map((x) => x.text)).join(" ")).trim();

const allOf = (ps: readonly PieceView[]): PieceView[] => ps.flatMap((p) => [p, ...allOf(p.children)]);

export function footFacts(x: DeckProjection): FootFacts {
  const from = (sizeOf(x.header.size)?.h ?? 7.5) * EMU * FOOT_FROM;
  const pieces = x.slides.flatMap((s) =>
    allOf(s.pieces).map((p) => ({ p, at: { slide: s.number, anchor: p.anchor, text: wordsOf(p) } })),
  );
  return {
    footer: footOf(x, "ftr"),
    number: footOf(x, "sldNum"),
    next: x.header.foot?.next ?? [],
    layouts: new Map(x.slides.map((s) => [s.number, s.layout])),
    boxes: pieces
      .filter(({ p }) => p.file.placeholder === null && p.box !== null && p.box.y + p.box.h / 2 >= from)
      .map((e) => e.at)
      .filter((e) => e.text !== ""),
    footers: pieces.filter(({ p }) => p.file.placeholder?.type === "ftr").map((e) => e.at),
  };
}

const slides = (ns: readonly number[]): string => `slide${ns.length === 1 ? "" : "s"} ${ranges(ns)}`;
const upper = (s: string): string => `${s.charAt(0).toUpperCase()}${s.slice(1)}`;
const list = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const anchors = (bs: readonly AtFoot[]): string => bs.map((b) => `{${b.anchor}}`).join(", ");
const numbered = (bs: readonly AtFoot[]): number[] => [...new Set(bs.map((b) => b.slide))];

/** "7", "Page 7", "7 of 12", "7 / 12": words that are the slide's own number. */
const isOwnNumber = (b: AtFoot): boolean => {
  const n = /^(?:(?:page|slide)\s+)?(\d+)(?:\s*(?:\/|of)\s*\d+)?$/iu.exec(b.text)?.[1];
  return Number(n) === b.slide;
};
const FIELD = /^(?:(?:page|slide)\s+)?⟦slide number⟧$/iu;

/** What the save asked of the deck's foot: the footer's words, and whether numbers go on or off. */
interface Asked {
  readonly footer: string | null;
  readonly numbers: string | null;
}

function askedOf(written: readonly Change[]): Asked | null {
  const ops = written.flatMap((c) =>
    "footers" in c.op ? [c.op.footers as { footer?: string; numbers?: string }] : [],
  );
  if (ops.length === 0) return null;
  return {
    footer: ops.find((o) => o.footer !== undefined)?.footer ?? null,
    numbers: ops.find((o) => o.numbers !== undefined)?.numbers ?? null,
  };
}

/** A place the save asked for: its name, the slides with and without it, and whether title slides were to show it. */
interface Kind {
  readonly name: string;
  readonly foot: Foot;
  readonly titles: boolean;
}

/** Why slide `n` shows no place of the kind; null where it shows one. */
function whyNone(f: FootFacts, k: Kind, n: number): string | null {
  if (k.foot.on.includes(n)) return null;
  if (!k.titles && k.foot.titles.includes(n)) return "title";
  return `neither the layout ${q(f.layouts.get(n) ?? "")} nor its master holds the place, and a save makes none on a master`;
}

/** The slides without what the save put on the others, each group with its reason. */
function without(f: FootFacts, kinds: readonly Kind[]): string[] {
  const groups = new Map<string, number[]>();
  for (const n of f.layouts.keys()) {
    const why = kinds.map((k) => whyNone(f, k, n));
    if (why.every((w) => w === null)) continue;
    const id = JSON.stringify(why);
    groups.set(id, [...(groups.get(id) ?? []), n]);
  }
  return [...groups].map(([id, ns]) => {
    const why = JSON.parse(id) as (string | null)[];
    const one = ns.length === 1;
    const said = (w: string): string =>
      w !== "title" ? w : one ? "it is a title slide" : titleSlides(ns);
    const parts = [...new Set(why)].flatMap((w) => {
      if (w === null) return [];
      const names = kinds.filter((_, i) => why[i] === w).map((k) => k.name);
      return [`${names.length > 1 ? "neither" : `no ${names[0] ?? ""}`}: ${said(w)}`];
    });
    return `${upper(slides(ns))} ${one ? "has" : "have"} ${parts.join("; and ")}`;
  });
}

/** The layouts that hold a place they did not hold before the save. */
function gained(base: DeckBase, now: DeckBase): string[] {
  if (base.footers === null) return [];
  const by = new Map<string, string[]>();
  for (const [layout, places] of Object.entries(now.footers ?? {})) {
    const fresh = places.filter((p) => !(base.footers?.[layout] ?? []).includes(p));
    if (fresh.length === 0) continue;
    const key = list(fresh);
    by.set(key, [...(by.get(key) ?? []), q(layout)]);
  }
  return [...by].map(
    ([places, names]) =>
      `The layout${names.length === 1 ? "" : "s"} ${list(names)} gained a ${places} place from ${names.length === 1 ? "its" : "their"} master`,
  );
}

/** What the slides show twice: the footer's words, or the number, in a text box at the foot. */
function twice(f: FootFacts, footer: boolean, number: boolean): string[] {
  const words = new Map(f.footers.map((x) => [x.slide, x.text] as const));
  const pasted = f.boxes.filter((b) => b.text === words.get(b.slide));
  const typed = f.boxes.filter((b) => f.number.on.includes(b.slide) && isOwnNumber(b));
  const fields = f.boxes.filter((b) => f.number.on.includes(b.slide) && FIELD.test(b.text));
  const line = (bs: readonly AtFoot[], what: string, two: string): string =>
    `${slides(numbered(bs))} also show${numbered(bs).length === 1 ? "s" : ""} ${what} (${anchors(bs)}): delete ${bs.length === 1 ? "that line" : "those lines"}, or ${numbered(bs).length === 1 ? "the slide" : "each slide"} shows ${two}`;
  return [
    ...(footer && numbered(pasted).length > 1
      ? [line(pasted, "the footer's words in a text box", "them twice")]
      : []),
    ...(number && typed.length > 0 ? [line(typed, "a typed number", "two")] : []),
    ...(number && fields.length > 0 ? [line(fields, "a number in a text box", "two")] : []),
  ];
}

/** The footers that say other words than the deck's: a footer of several paragraphs is the slide's own. */
function kept(f: FootFacts, words: string): string[] {
  const own = f.footers.filter((x) => x.text !== words);
  return own.length === 0
    ? []
    : [`${upper(slides(numbered(own)))} keep${numbered(own).length === 1 ? "s its" : " their"} own footer (${anchors(own)}): change its words on its line`];
}

/** The receipt's lines on the deck's footer and slide numbers, where the save set either. */
export function footToldLines(base: DeckBase, now: DeckBase, f: FootFacts, written: readonly Change[]): string[] {
  const asked = askedOf(written);
  if (asked === null) return [];
  const footer = asked.footer !== null;
  const number = asked.numbers !== null && asked.numbers !== "off";
  const titles = asked.numbers === "on, title slides too";
  const kinds: Kind[] = [
    ...(footer ? [{ name: "footer", foot: f.footer, titles: false }] : []),
    ...(number ? [{ name: "slide number", foot: f.number, titles }] : []),
  ];
  const on = (k: Foot): string => (k.on.length === 0 ? "no slide yet" : slides(k.on));
  const next = kinds.map((k) => k.name).filter((n) => f.next.includes(n as "footer"));
  const later =
    kinds.length === 0 || next.length === 0
      ? ""
      : `; a slide added later gets ${next.length === 2 ? "both" : next[0] === "footer" ? "it" : "its own"}`;
  const same = kinds.length === 2 && ranges(f.footer.on) === ranges(f.number.on);
  const where = same
    ? `The footer and the slide number are on ${on(f.footer)}`
    : upper(kinds.map((k) => `the ${k.name} is on ${on(k.foot)}`).join(", "));
  return [
    ...(kinds.length === 0
      ? ["No slide shows its number, and a slide added later gets none"]
      : [`${where}${number ? ", each number a field that counts itself" : ""}${later}`]),
    ...without(f, kinds),
    ...(asked.footer === null ? [] : kept(f, oneLine(asked.footer))),
    ...gained(base, now),
    ...twice(f, footer, number || (footer && f.number.on.length > 0)).map(upper),
  ].map((l) => `- ${l}`);
}
