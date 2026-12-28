// What is wrong with how the boxes of one slide stand on it: words that need more room than their box has, a box over
// the words of another, and what lies off the slide. It is ao open's own measure, in its ⚑ lines' words, less what no
// viewer minds: what runs onto nothing, and pieces that stand on one another as they were meant to, which the check
// passes over too (found/deck-meant.ts, found/deck-set-on.ts).
import type { DeckFlag, FitFact, OpenDocument, PieceView } from "@agentic-office/contracts";
import { flagOn, piecesByAnchor, type FolderSlide } from "@agentic-office/service/ao/deck";
import { packagePart } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { frameOf, intersect, layoutBody, packMetrics, type PieceExtent } from "@agentic-office/service/core/fit";
import { bodyWays, geometryKey, slideGeometry } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import type { AnchorId, Box, Emu } from "@agentic-office/types";
import { groundsOf } from "./behind.ts";
import { colorsOf } from "./departs.ts";
import { inkSeen, slideFit, type DrawnDeck, type Placed } from "./drawn.ts";
import { inksOf } from "./faint.ts";
import { runsPerhaps } from "./found/deck-lands.ts";
import { pairMeant } from "./found/deck-meant.ts";
import { onPurpose } from "./found/deck-set-on.ts";
import { leaves, slideOf, type Slide } from "./found/drawn-slide.ts";
import { pixelsIn } from "./image-parts.ts";
import type { Columns } from "./ink.ts";
import { ontoNothing, withinError } from "./onto-nothing.ts";

type Flag<F extends DeckFlag["flag"]> = Extract<DeckFlag, { readonly flag: F }>;

/** One of them, on the piece with this anchor; `said`: the words of its ⚑ line. Lengths are in EMU. */
export type Misfit = { readonly anchor: string; readonly said: string } & (
  | { readonly kind: "over"; readonly by: number; readonly needs: number }
  /** `other`: the piece behind it. */
  | { readonly kind: "covers"; readonly other: string; readonly w: number; readonly h: number }
  | { readonly kind: "outside"; readonly side: Flag<"off_slide">["side"]; readonly by: number; readonly wholly: boolean }
);

export interface MeasuredDeck {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** An image part's ink by column (image-parts.ts). */
  readonly ink: (part: string) => Columns | null;
}

/** An overrun under this, 0.12 in, shows in no slide, but where it is half a line of small print. */
const SEEN = 109_728;
/** What a face that is not at hand takes at the least of its stand-in's widths, and of the height of its lines. */
const [NARROWER, LOWER] = [0.85, 0.9];

interface On {
  readonly d: DrawnDeck;
  readonly s: Slide;
  readonly views: ReadonlyMap<string, PieceView>;
}

const shows = (by: number, e: PieceExtent | undefined): boolean => by >= SEEN || (e !== undefined && e.words.length > 0 && by >= Math.min(...e.words.map((l) => l.h)) / 2);

/** The overflow of words whose own face is not at hand, where they need more than their box has in any face; else null. */
function sureOver({ d, s }: On, [p, path]: Placed, fit: FitFact | null): Flag<"overflows"> | null {
  if (fit?.metrics !== "approximate" || fit.needs === null || fit.needs * LOWER <= fit.has || p.text === null) return null;
  const { w, h } = frameOf(s.fit.slide, path, p);
  const box = { x: 0 as Emu, y: 0 as Emu, w, h };
  const least = layoutBody(p.text, { ...box, w: Math.round(w / NARROWER) as Emu }, d.deck, s.fit.slide, { piece: path }, packMetrics());
  if (least.needs * LOWER <= fit.has) return null;
  return { flag: "overflows", by: (fit.needs - fit.has) as Emu, needs: fit.needs, ...bodyWays(d.deck, s.fit.slide, path, p.text, box, packMetrics(), p.placeholder?.type ?? null) };
}
const about = (said: string): string => said.replace(/overflows by ([\d.]+) in \(needs ([\d.]+) in\)/u, "overflows by about $1 in (needs about $2 in, measured with a font of other widths)");

/** The part of a piece that stands in its own box, whatever its words run past. */
const boxed = (p: Placed | undefined): Box | null => {
  const e = p?.[2];
  return e?.extent == null ? null : (intersect(e.extent, p?.[0].box ?? e.box) ?? null);
};

/** Slide `i` of the deck, from 0; `filed`: its lines' pieces, and each one's own in the model by its anchor. */
export function misfits({ doc, deck, ink }: MeasuredDeck, i: number, filed: { readonly slide: FolderSlide; readonly pieces: ReadonlyMap<string, PieceModel> }): Misfit[] {
  const sf = slideFit(deck, i);
  if (sf === null) return [];
  const anchors = new Map([...filed.pieces].map(([a, m]) => [m, a] as const));
  const d: DrawnDeck = { deck, doc, fits: [], ink, anchorOf: (m) => anchors.get(m) ?? null };
  const at = new Map(sf.all.map((x) => [geometryKey(x[1]), x] as const));
  const geometry = slideGeometry(deck, sf.slide, i + 1, packMetrics(), (path) => (anchors.get(at.get(geometryKey(path))?.[0] as PieceModel) ?? null) as AnchorId | null, sf.fit);
  const on: On = { d, s: slideOf(d, sf), views: piecesByAnchor(filed.slide.pieces) };
  const byAnchor = new Map(sf.all.flatMap((x) => (anchors.has(x[0]) ? [[anchors.get(x[0]) ?? "", x] as const] : [])));
  const seen = inkSeen(deck, [...byAnchor].flatMap(([a, [m]]) => (on.views.has(a) ? [[on.views.get(a) as PieceView, m] as const] : [])), ink, new Map());
  let quiet: ((p: PieceModel, fit: FitFact | null) => boolean) | null = null;
  const isQuiet = (p: PieceModel, fit: FitFact | null): boolean => {
    const [nothing, error] = quiet === null ? [ontoNothing(deck, sf), withinError(deck, sf)] : [];
    quiet ??= (q, f) => nothing?.has(q) === true || error?.(q, f) === true;
    return quiet(p, fit);
  };
  return [...byAnchor].flatMap(([anchor, own]): Misfit[] => {
    const [p, path, extent] = own;
    const { fit = null, flags = [] } = geometry.get(geometryKey(path)) ?? {};
    const view = on.views.get(anchor);
    if (view === undefined) return [];
    const say = (f: DeckFlag): string => flagOn(view, f, on.views).replace(/^⚑ /u, "");
    const footless = flags.some((f) => f.flag === "past_place" && f.slide && f.by >= SEEN);
    return flags.flatMap((f): Misfit[] => {
      if (f.flag === "overflows" || f.flag === "may_overflow") {
        const over = f.flag === "overflows" ? f : sureOver(on, own, fit);
        if (over === null || !shows(over.by, extent) || isQuiet(p, fit) || (f.flag === "overflows" && runsPerhaps(d, on.s, anchor))) return [];
        return [{ kind: "over", anchor, by: over.by, needs: over.needs, said: f.flag === "overflows" ? say(over) : about(say(over)) }];
      }
      if (f.flag === "past_place") return f.by < SEEN ? [] : [{ kind: "over", anchor, by: f.by, needs: f.foot - p.box.y, said: say(f) }];
      // A table that is too high for its slide is told as that.
      if (f.flag === "off_slide" && footless && f.side === "bottom") return [];
      if (f.flag === "off_slide") return !isCut(on, path, f) || !seen(view, f) ? [] : [{ kind: "outside", anchor, side: f.side, by: f.by, wholly: f.wholly, said: say(f) }];
      if (f.flag !== "overlaps" || on.s.clicks) return [];
      const back = byAnchor.get(f.other);
      const least = Math.min(f.w, f.h);
      if (!shows(least, extent) && !shows(least, back?.[2])) return [];
      return back === undefined || isMeant(on, own, back, anchor, f) || !seen(view, f) ? [] : [{ kind: "covers", anchor, other: f.other, w: f.w, h: f.h, said: say(f) }];
    });
  });
}

/** Letters past an edge by less than this, 0.03 in, are not seen to be. */
const HAIR = 27_432;
/** Whether a viewer loses something of a piece past the slide's edge: letters, part of a picture, a table or a chart, or the edge of a box with words; a shape without words may run off on purpose, as a picture along a whole side does. */
function isCut({ d, s }: On, path: readonly number[], f: Flag<"off_slide">): boolean {
  if (f.wholly) return !s.clicks;
  const { cx, cy } = d.deck.size;
  const past = (b: Box, by: number): boolean => b.x < -by || b.y < -by || b.x + b.w > cx + by || b.y + b.h > cy + by;
  const spans = (b: Box): boolean => (f.side === "left" || f.side === "right" ? b.y <= SEEN && b.y + b.h >= cy - SEEN : b.x <= SEEN && b.x + b.w >= cx - SEEN);
  return leaves(s.fit, path).some(({ model, extent: e }) => {
    if (e.words.some((l) => past(l, HAIR))) return true;
    const isSeen = e.content || (e.text !== null && (e.opaque || model.outline));
    return isSeen && past(e.box, SEEN) && !(model.kind === "picture" && spans(e.box));
  });
}

const PICTURED: ReadonlySet<string> = new Set(["picture", "chart"]);
const isBoth = (i: Box | null): boolean => i !== null && i.w > 45_720 && i.h > 45_720;
/** Whether two pieces stand on one another on purpose, or only by what one's words run past its box. */
function isMeant({ d, s }: On, front: Placed, back: Placed, anchor: string, f: Flag<"overlaps">): boolean {
  // Words with nothing behind them on a picture or a chart are its caption or a label.
  if (!f.covers && PICTURED.has(back[0].kind) && !PICTURED.has(front[0].kind)) return true;
  const [a, b] = [boxed(front), boxed(back)];
  if (a === null || b === null || !isBoth(intersect(a, b))) return true;
  return onPurpose(d, s, !f.covers, [back, front]) || pairMeant(d, s, anchor, f.other) || isGhost(d, s, back);
}

/** Words in nearly the colour of what is behind them, such as a chapter's number set large and pale, are no words to read. */
const GHOST = 1.5;
function isGhost({ deck, doc }: DrawnDeck, { fit: sf }: Slide, [p, path]: Placed): boolean {
  const colors = colorsOf(deck, deck.slides.indexOf(sf.slide));
  if (p.text === null || p.fill !== "none" || colors === null) return false;
  const xml = (part: string): string => packagePart(doc, part)?.xml?.text ?? "";
  const ground = groundsOf({ deck, doc, xml, pixels: pixelsIn(doc) }, sf, colors).get(p)?.on.rgb ?? null;
  const inks = ground === null ? [] : inksOf(deck, sf, { piece: path }, p.text, ground);
  return ground !== null && inks.length > 0 && inks.every((ink) => contrast(ink.rgb, ground) < GHOST);
}
