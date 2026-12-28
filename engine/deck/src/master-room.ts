// What a picture on the slide masters must keep clear of: the places of the layouts the slides use, what the layouts and
// the masters draw, and what the slides that show it hold. From it, the free place master.md offers (free-place.ts).
import type { Box } from "@agentic-office/types";
import { footersOn, showsPlace } from "@agentic-office/service/core/pieces";
import {
  masterMatch,
  type DeckModel,
  type LayoutModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import type { InchBox } from "@agentic-office/service/ao/deck";
import type { SlideFit } from "./drawn.ts";
import { freePlace, type Free } from "./free-place.ts";

export const EMU = 914_400;
export const inches = (b: Box): InchBox => ({ x: b.x / EMU, y: b.y / EMU, w: b.w / EMU, h: b.h / EMU });

const FOOT = ["ftr", "sldNum", "dt"] as const;

/** A layout's place with the box it has, its own or its master's. */
export interface Place {
  readonly name: string;
  readonly foot: boolean;
  readonly box: Box;
}

/** The layouts the slides of a master use that show its pieces, each with its slides. */
export const layoutsShown = (
  deck: DeckModel,
  m: MasterModel,
): { readonly layout: LayoutModel; readonly slides: readonly SlideModel[] }[] =>
  m.layouts.flatMap((layout) => {
    const slides = deck.slides.filter(
      (s) => s.master === m.part && s.layout === layout.part && s.showMasterShapes,
    );
    return layout.showMasterShapes && slides.length > 0 ? [{ layout, slides }] : [];
  });

type Shown = ReturnType<typeof layoutsShown>[number];

/** A layout's places its slides show: a footer, date or number where one of them does, or a new slide would. */
export function placesShown(deck: DeckModel, m: MasterModel, { layout, slides }: Shown): Place[] {
  const next = footersOn(deck, m);
  return layout.placeholders.flatMap((p) => {
    const box = p.box ?? masterMatch(m, p.type)?.box ?? null;
    const foot = FOOT.find((t) => t === p.type);
    if (box === null || (foot !== undefined && next?.[foot] !== true && !slides.some((s) => showsPlace(s, foot))))
      return [];
    return [{ name: String(p.name), foot: foot !== undefined, box }];
  });
}

/** A drawing over most of the slide is behind everything, and nothing to keep clear of. */
const BEHIND = 0.9;
/** The least margin, in inches, at a slide's sides. */
const MARGIN = 0.25;

interface Taken {
  readonly places: Box[];
  readonly drawn: Box[];
  readonly feet: Box[];
}

function takenOn(
  deck: DeckModel,
  m: MasterModel,
  fits: ReadonlyMap<SlideModel, SlideFit>,
  except: ReadonlySet<PieceModel>,
): Taken {
  const area = deck.size.cx * deck.size.cy;
  const boxOf = (ps: readonly PieceModel[]): Box[] =>
    ps
      .filter((p) => !p.hidden && !except.has(p) && p.box.w * p.box.h < BEHIND * area)
      .map((p) => p.box);
  const shown = layoutsShown(deck, m);
  const places = shown.flatMap((x) => placesShown(deck, m, x));
  const onSlides = shown.flatMap(({ slides }) =>
    slides.flatMap((s) =>
      (fits.get(s)?.all ?? []).flatMap(([p, , e]) => {
        if (e === undefined || p.hidden || p.kind === "group" || except.has(p)) return [];
        const solid = (e.content || e.opaque) && e.box.w * e.box.h < BEHIND * area;
        return [...(solid ? [e.box] : []), ...e.words];
      }),
    ),
  );
  return {
    places: places.flatMap((p) => (p.foot ? [] : [p.box])),
    drawn: [...boxOf(m.shapes), ...shown.flatMap(({ layout }) => boxOf(layout.shapes)), ...onSlides],
    feet: places.flatMap((p) => (p.foot ? [p.box] : [])),
  };
}

/** A free place, and whether it is clear of the layouts' own places too, not only of what the slides hold now. */
export interface Offered extends Free {
  readonly ofPlaces: boolean;
}

/**
 * Where a picture of the size (inches) stands clear on every slide the masters' pieces show on; `except`: itself, and the
 * slides' copies of it, which are to go. Null where no corner has room for half of it.
 */
export function offered(
  deck: DeckModel,
  masters: readonly MasterModel[],
  fits: readonly (SlideFit | null)[],
  size: { readonly w: number; readonly h: number },
  except: ReadonlySet<PieceModel> = new Set(),
): Offered | null {
  const bySlide = new Map(fits.flatMap((f) => (f === null ? [] : [[f.slide, f] as const])));
  const all = masters.map((m) => takenOn(deck, m, bySlide, except));
  const [places, drawn, feet] = [
    all.flatMap((t) => t.places),
    all.flatMap((t) => t.drawn),
    all.flatMap((t) => t.feet),
  ].map((bs) => bs.map(inches)) as [InchBox[], InchBox[], InchBox[]];
  const [w, h] = [deck.size.cx / EMU, deck.size.cy / EMU];
  // A place as wide as the slide, a full picture's, keeps no margin to line up with.
  const spans = [{ x: MARGIN, w: 0 }, { x: w - MARGIN, w: 0 }];
  const inside = places.filter((b) => b.x >= MARGIN && b.x + b.w <= w - MARGIN);
  const middles = feet.map((b) => b.y + b.h / 2);
  const room = {
    w,
    h,
    left: Math.min(...(inside.length === 0 ? spans : inside).map((b) => b.x)),
    right: Math.max(...(inside.length === 0 ? spans : inside).map((b) => b.x + b.w)),
    foot: middles.length === 0 ? null : middles.reduce((a, b) => a + b, 0) / middles.length,
  };
  const whole = freePlace(size, { ...room, taken: [...places, ...drawn, ...feet] });
  if (whole !== null) return { ...whole, ofPlaces: true };
  const now = freePlace(size, { ...room, taken: [...drawn, ...feet] });
  return now === null ? null : { ...now, ofPlaces: false };
}
