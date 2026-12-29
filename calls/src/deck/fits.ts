// How the boxes of a deck's slides stand on them, by ao's one measure (engine/deck fits.ts): beside a box's line as data,
// and of two versions of a deck what is wrong in the newer one and was not so before, each once, as a note.
import { misfits, type Misfit } from "@agentic-office/deck/fits";
import { inksOf } from "@agentic-office/deck/image-parts";
import { piecesIn, placeAcross } from "@agentic-office/service/core/deck-compare";
import type { PieceModel } from "@agentic-office/service/core/pml";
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
      ...(over === undefined ? {} : { over: { by: points(over.by), needs: points(over.needs), ...(over.across ? { across: true } : {}) } }),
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

/** One of them on a slide, by its number from 0. */
export interface Standing {
  readonly slide: number;
  readonly misfit: Misfit;
}
const standingOn = (side: Side, n: number, stood: (m: Misfit) => boolean): Standing[] => wrongOn(side, n).flatMap((misfit) => (stood(misfit) ? [] : [{ slide: n, misfit }]));

const CODES = { over: "words_over", covers: "box_covers", outside: "off_slide" } as const;
/** What is wrong, a note each. */
function told(side: Side, all: readonly Standing[]): Told[] {
  return [...Map.groupBy(all, (s) => s.slide)].flatMap(([n, on]) => {
    const names = new Map(side.lines(n).map((l) => [l.line, l.text.split(/ · |: |:$/u)[0] ?? ""] as const));
    return on.map(({ misfit: m }) => ({ code: CODES[m.kind], line: m.anchor, slide: n + 1, said: inACall(`slide ${n + 1}, ${names.get(m.anchor) ?? "box"} ${m.anchor}: ${m.said}`) }));
  });
}
type Told = Note & { readonly line: string; readonly slide: number };

const slidesIn = (side: Side): number[] => side.file.side.asRead.slides.map((_, n) => n);
/** All that is wrong in a deck. */
export const standingIn = (side: Side): Standing[] => slidesIn(side).flatMap((n) => standingOn(side, n, () => false));
export const misfitsIn = (side: Side): Told[] => told(side, standingIn(side));

/** What is wrong in the newer deck that was not so in the older. */
export function newlyStanding(d: Difference): Standing[] {
  const { old, now, diff, turned } = d;
  // What a master, a layout, the theme or the slides' size sets may move the words of any slide.
  const [was, is] = [old, now].map((s) => s.file.side.asRead.size);
  const isOfAll = diff.standing.length > 0 || was?.cx !== is?.cx || was?.cy !== is?.cy;
  const changed = new Set([...diff.slides.map((s) => (turned ? s.a : s.b)), ...(turned ? diff.gone : diff.added)]);
  // The older deck's slides are measured only where the newer one's have something wrong.
  return slidesIn(now).filter((n) => (isOfAll || changed.has(n)) && wrongOn(now, n).length > 0).flatMap((n) => standingOn(now, n, stoodIn(d, n)));
}
export const newMisfits = (d: Difference): Told[] => told(d.now, newlyStanding(d));

/** The boxes a fault is of: the one it is told on, and the one behind it. */
const boxesOf = (m: Misfit): string[] => [m.anchor, ...(m.kind === "covers" ? [m.other] : [])];
/** What a fault is: its kind, its boxes, whichever is in front, by `nameOf`, and the edge it runs past. */
const keyOf = (m: Misfit, nameOf: (box: string) => string | undefined): string => [m.kind, m.kind === "outside" ? m.side : "", ...boxesOf(m).map((a) => nameOf(a) ?? a).toSorted()].join(" ");

/** Whether something that is wrong on slide `n` of the newer deck was so in the older, as far to a hair, on the same boxes. */
function stoodIn({ old, now, diff, turned }: Difference, n: number): (m: Misfit) => boolean {
  const own = placeAcross(diff, !turned, { slide: n, unit: "slide", path: [] })?.slide ?? null;
  if (own === null) return stoodElsewhere(old, now, n);
  const [paths, had] = [pathsOn(now, n), pathsOn(old, own)];
  /** Where a box stood, by its path from the top of the slide. */
  const before = (box: string): string | undefined => {
    const path = paths.get(box);
    return path === undefined ? undefined : placeAcross(diff, !turned, { slide: n, unit: "box", path })?.path.join(".");
  };
  const stood = wrongOn(old, own).map((m) => ({ key: keyOf(m, (a) => had.get(a)?.join(".")), reach: reachOf(m) }));
  return (m) => stood.some((h) => h.key === keyOf(m, before) && reachOf(m) - h.reach < GROWN);
}
/** Where each box of a slide stands, by its line: its path from the top of the slide. */
function pathsOn(side: Side, n: number): ReadonlyMap<string, readonly number[]> {
  const at = new Map(piecesIn(side.file.side.asRead.slides[n]?.pieces ?? []).map((p) => [p.piece, p.path] as const));
  return new Map([...(side.filed(n)?.pieces ?? [])].flatMap(([line, piece]) => (at.has(piece) ? [[line, at.get(piece) ?? []] as const] : [])));
}

/** A box by its words and its place, by which one on a copy of a slide is known. */
const signOf = ({ text, table, box }: PieceModel): string => JSON.stringify([[...(text === null ? [] : [text]), ...(table?.rows.flatMap((r) => r.cells.map((c) => c.text)) ?? [])].map((b) => b.paragraphs.map((p) => p.runs.map((r) => ("text" in r ? r.text : ""))).flat()), box]);

/** The same of a new slide: whether any slide of the older deck had it, on boxes with these words in this place, as the one it was copied from has. */
function stoodElsewhere(old: Side, now: Side, n: number): (m: Misfit) => boolean {
  const slides = old.file.open.held("deck signs", () => old.file.side.asRead.slides.map((s) => new Set(piecesIn(s.pieces).map((p) => signOf(p.piece)))));
  const nameIn = (side: Side, k: number) => (a: string): string | undefined => {
    const piece = side.filed(k)?.pieces.get(a);
    return piece === undefined ? undefined : signOf(piece);
  };
  return (m) => {
    const key = keyOf(m, nameIn(now, n));
    const sign = nameIn(now, n)(m.anchor) ?? "";
    return slides.some((signs, k) => signs.has(sign) && wrongOn(old, k).some((w) => keyOf(w, nameIn(old, k)) === key && reachOf(m) - reachOf(w) < GROWN));
  };
}
