// How the boxes of a deck's slides stand on them, by ao's one measure (engine/deck fits.ts): beside a box's line as data,
// and of two versions of a deck what is wrong in the newer one and was not so before, each once, as a note.
import { misfits, type Misfit } from "@agentic-office/deck/fits";
import { inksOf } from "@agentic-office/deck/image-parts";
import { piecesIn, placeAcross } from "@agentic-office/service/core/deck-compare";
import type { Difference } from "../deck-pairs/compare.ts";
import type { Side } from "../deck-pairs/places.ts";
import type { Note } from "../types.ts";
import { inACall } from "./said.ts";
import type { DeckFits } from "./types.ts";

const EMU_IN_POINT = 12_700;
const points = (emu: number): number => Math.round(emu / (EMU_IN_POINT / 10)) / 10;

/** What is wrong on a slide, by its number from 0; it is measured once for as long as the file is held. */
function wrongOn({ file, filed }: Side, n: number): readonly Misfit[] {
  const { doc, asRead: deck } = file.side;
  const [known, ink] = [file.open.held("deck fits", () => new Map<number, readonly Misfit[]>()), file.open.held("deck inks", () => inksOf(doc))];
  const its = known.has(n) ? null : filed(n);
  if (its !== null) known.set(n, misfits({ doc, deck, ink }, n, its));
  return known.get(n) ?? [];
}

/** Each box's own, by its line. */
export function fitsOf(side: Side, n: number): ReadonlyMap<string, DeckFits> {
  const of = (all: readonly Misfit[]): DeckFits => {
    const over = all.find((m) => m.kind === "over");
    const outside = all.find((m) => m.kind === "outside");
    const covers = all.filter((m) => m.kind === "covers").map((m) => ({ line: m.other, wide: points(m.w), high: points(m.h) }));
    return {
      ...(over === undefined ? {} : { over: { by: points(over.by), needs: points(over.needs) } }),
      ...(covers.length === 0 ? {} : { covers }),
      ...(outside === undefined ? {} : { outside: { side: outside.side, by: points(outside.by), wholly: outside.wholly } }),
      said: all.map((m) => inACall(m.said)).join(" "),
    };
  };
  return new Map([...Map.groupBy(wrongOn(side, n), (m) => m.anchor)].map(([line, all]) => [line, of(all)] as const));
}

/** A fault that was there and reaches this much further, 0.1 in, is a new one: less than a line of small print. */
const GROWN = 91_440;
const reachOf = (m: Misfit): number => (m.kind === "covers" ? Math.min(m.w, m.h) : m.by);

const CODES = { over: "words_over", covers: "box_covers", outside: "off_slide" } as const;
/** What is wrong on slide `n`, a note each, less what `stood` says was so before. */
function told(side: Side, n: number, stood: (m: Misfit) => boolean): Told[] {
  const wrong = wrongOn(side, n).filter((m) => !stood(m));
  const names = new Map(wrong.length === 0 ? [] : side.lines(n).map((l) => [l.line, l.text.split(/ · |: |:$/u)[0] ?? ""] as const));
  return wrong.map((m) => ({ code: CODES[m.kind], line: m.anchor, slide: n + 1, said: inACall(`slide ${n + 1}, ${names.get(m.anchor) ?? "box"} ${m.anchor}: ${m.said}`) }));
}
type Told = Note & { readonly line: string; readonly slide: number };

const slidesIn = (side: Side): number[] => side.file.side.asRead.slides.map((_, n) => n);
/** All that is wrong in a deck. */
export const misfitsIn = (side: Side): Told[] => slidesIn(side).flatMap((n) => told(side, n, () => false));

/** What is wrong in the newer deck that was not so in the older. `copied`: slides of the older one that new ones were made like. */
export function newMisfits(d: Difference, copied: readonly number[] = []): Told[] {
  const { old, now, diff, turned } = d;
  // What a master, a layout, the theme or the slides' size sets may move the words of any slide.
  const [was, is] = [old, now].map((s) => s.file.side.asRead.size);
  const isOfAll = diff.standing.length > 0 || was?.cx !== is?.cx || was?.cy !== is?.cy;
  const changed = new Set([...diff.slides.map((s) => (turned ? s.a : s.b)), ...(turned ? diff.gone : diff.added)]);
  // The older deck's slides are measured only where the newer one's have something wrong.
  return slidesIn(now).filter((n) => (isOfAll || changed.has(n)) && wrongOn(now, n).length > 0).flatMap((n) => told(now, n, stoodIn(d, n, copied)));
}

/** Where each box of a slide stands, by its line: its path from the top of the slide. */
function pathsOn(side: Side, n: number): ReadonlyMap<string, readonly number[]> {
  const at = new Map(piecesIn(side.file.side.asRead.slides[n]?.pieces ?? []).map((p) => [p.piece, p.path] as const));
  return new Map([...(side.filed(n)?.pieces ?? [])].flatMap(([line, piece]) => (at.has(piece) ? [[line, at.get(piece) ?? []] as const] : [])));
}

/**
 * Whether something that is wrong on slide `n` of the newer deck was so in the older, as far to a hair, on the same boxes, or
 * on those of a slide that this one was made like.
 */
function stoodIn({ old, now, diff, turned }: Difference, n: number, copied: readonly number[]): (m: Misfit) => boolean {
  const own = placeAcross(diff, !turned, { slide: n, unit: "slide", path: [] })?.slide ?? null;
  const paths = pathsOn(now, n);
  /** The boxes that a fault is of, by where they stood in the older deck. */
  const before = (m: Misfit): string | null => {
    const all = [m.anchor, ...(m.kind === "covers" ? [m.other] : [])].map((a) => paths.get(a));
    const old = all.map((path) => (path === undefined ? null : own === null ? path : placeAcross(diff, !turned, { slide: n, unit: "box", path })?.path));
    return old.every((path) => path != null) ? keyOf(m, old.map((path) => path?.join(".") ?? "")) : null;
  };
  const had = (own === null ? copied : [own]).flatMap((k) => {
    const at = pathsOn(old, k);
    return wrongOn(old, k).map((m) => ({ key: keyOf(m, [m.anchor, ...(m.kind === "covers" ? [m.other] : [])].map((a) => at.get(a)?.join(".") ?? "")), reach: reachOf(m) }));
  });
  return (m) => {
    const key = before(m);
    return had.some((h) => h.key === key && reachOf(m) - h.reach < GROWN);
  };
}
/** What a fault is: its kind, its boxes, whichever is in front, and the edge it runs past. */
const keyOf = (m: Misfit, boxes: readonly string[]): string => [m.kind, m.kind === "outside" ? m.side : "", ...boxes.toSorted()].join(" ");
