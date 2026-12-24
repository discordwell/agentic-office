// A deck whose slides were made wider and its layouts left as they were, as a script leaves a template of which it sets
// the slide's width alone: every place ends where the narrower slide did, so titles stand off the slide's middle and a
// part of each slide on the right is bare. Told where the places of all layouts in use have the margins of one narrower
// slide of a usual form, and no layout or master draws anything past it.
import type { Finding } from "@agentic-office/service/ao/check";
import { effectivePara, layoutOf, masterOf, matchPlaceholder, type DeckModel, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import { hasText } from "@agentic-office/service/core/fit";
import type { Box } from "@agentic-office/types";
import { fresh, type DeckLook } from "./parts.ts";

const IN = 914_400;
/** What a place may stand past the narrower slide's edge and still end at it. */
const HAIR = 0.05 * IN;
/** The least share of the slide its layouts leave bare on the right for it to be seen. */
const BARE = 0.1;
/** A slide's width to its height, as programs offer them; and how near a width comes to be taken for one. */
const FORMS = [4 / 3, 16 / 10, 16 / 9];
const NEAR = 0.012;
/** The widths of the slides programs start with, 10 in and 13.33 in, whatever height was set since. */
const WIDTHS = [10 * IN, (40 / 3) * IN];

const near = (a: number, b: number): boolean => Math.abs(a - b) <= NEAR * b;
const rightOf = (b: Box): number => b.x + b.w;
const FOOT: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);

interface Places {
  /** Of its words' and pictures' places, foot apart. */
  readonly own: readonly Box[];
  /** Of all it draws or keeps a place for. */
  readonly all: readonly Box[];
}

/** The places a slide's layout gives, and what the layout and its master draw. */
function placesOf(deck: DeckModel, s: SlideModel): Places {
  const [layout, master] = [layoutOf(deck, s), masterOf(deck, s)];
  const places = (layout?.placeholders ?? []).flatMap((p) => {
    const box = p.box ?? matchPlaceholder(layout, master, { type: p.type, idx: p.idx }).master?.box ?? null;
    return box === null ? [] : [{ box, foot: FOOT.has(p.type) }];
  });
  const drawn = [layout, layout?.showMasterShapes === false ? null : master].flatMap((x) => (x?.shapes ?? []).filter((q) => q.placeholder === null && !q.hidden).map((q) => q.box));
  return { own: places.flatMap((p) => (p.foot ? [] : [p.box])), all: [...places.map((p) => p.box), ...drawn] };
}

/** The width of the slide the places were made for, by their two margins: null where they were made for this one, or for none that is known. */
function madeFor({ size }: DeckModel, { own, all }: Places): number | null {
  if (own.length === 0) return null;
  const left = Math.min(...own.map((b) => b.x));
  const margins = left + Math.max(...own.map(rightOf));
  const width = [...WIDTHS, ...FORMS.map((f) => f * size.cy)].find((w) => near(margins, w));
  if (width === undefined || left <= 0 || width >= size.cx * (1 - BARE)) return null;
  return all.every((b) => rightOf(b) <= width + HAIR) ? width : null;
}

const byLayout = (p: PieceModel): boolean => p.placeholder !== null && !FOOT.has(p.placeholder.type) && (p.boxFrom === "layout" || p.boxFrom === "master") && hasText(p.text);

/** Whether a slide's title is centred in a place its layout gives it. */
const centred = (deck: DeckModel, s: SlideModel): boolean =>
  s.pieces.some((p, i) => (p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle") && byLayout(p) && effectivePara(deck, s, { piece: [i] }, 0).align === "ctr");

const inches = (emu: number): string => String(Number((emu / IN).toFixed(2)));

/** What the deck shows, of the slides whose words stand in their layouts' places. */
function shown(deck: DeckModel, width: number, placed: readonly SlideModel[]): string | null {
  const most = (n: number): boolean => n * 2 > deck.slides.length;
  const many = (n: number): string => (n === deck.slides.length ? (n === 1 ? "the slide" : `all ${n} slides`) : `${n} of the ${deck.slides.length} slides`);
  const bare = placed.filter((s) => s.pieces.every((p) => p.hidden || rightOf(p.box) <= width + HAIR));
  if (most(bare.length))
    return `on ${many(bare.length)} the title and the text stand in the left ${Math.round((100 * width) / deck.size.cx)}% and the rest is empty`;
  const titles = placed.filter((s) => centred(deck, s));
  return most(titles.length) ? `on ${many(titles.length)} the title is centred ${inches((deck.size.cx - width) / 2)} in to the left of the slide's middle` : null;
}

/** `had`: how wide the slides were before the change; null of a new deck, whose maker wants it as wide as it is. */
function narrowIn(deck: DeckModel, had: number | null): Finding[] {
  const placed = deck.slides.filter((s) => s.pieces.some(byLayout));
  const widths = new Map(placed.map((s) => [s.layout, s] as const));
  const made = [...widths.values()].map((s) => madeFor(deck, placesOf(deck, s)));
  const [width] = made;
  if (width === undefined || width === null || !made.every((w) => w !== null && near(w, width))) return [];
  const seen = shown(deck, width, placed);
  if (seen === null) return [];
  const [was, is] = [inches(width), inches(deck.size.cx)];
  return [
    {
      key: "layouts narrower than the slides",
      at: "the slide layouts",
      seen: `${seen}, as they are drawn for a slide ${was} in wide and the slides are ${is} in wide`,
      fix: `Multiply by ${(deck.size.cx / width).toFixed(3)} the left edge and the width of each place that the slide master and its layouts set themselves (a:xfrm), as the others follow the master${had !== null && near(width, had) ? `, or make the slides ${was} in wide again` : ""}`,
      rank: 1,
    },
  ];
}

export const narrowLayouts = (at: DeckLook): Finding[] => fresh(at, ({ deck }) => narrowIn(deck, at.was?.deck.size.cx ?? null));
