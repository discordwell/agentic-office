// What every deck result shares: the view's environment for one draft and arm, the header, each slide's line and the
// ⚑ it holds in this arm, and each slide's geometry, computed once per result. With classes off, or in the plain
// view, there are no classes, no class names and no departures; with geometry other than "flags", no fit, overlap or
// off-slide flag.
import type { DeckFlag, DeckHeader, SlideLine } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import type { SlideModel } from "../pml/index.ts";
import { chartAxisFlags, chartTexts } from "./chart.ts";
import { textClasses } from "./classes.ts";
import { notesTwins } from "./twins.ts";
import { deckDepartures } from "./departures.ts";
import { slideGeometry, type PieceGeometry } from "./geometry.ts";
import { deckHeader } from "./header.ts";
import { isLook, LOOK_CAP, offLayout, type LookFlag } from "./look.ts";
import { hasText } from "./members.ts";
import { placeClasses } from "./places.ts";
import { shapeClasses } from "./shapes.ts";
import type { DeckState, DeckViewContext } from "./state.ts";
import { plainText } from "./text.ts";
import { unitKey, unitOf, type ViewEnv } from "./views.ts";
import { coreProps } from "../pml/core-props.ts";

// A draft is a value, so what is worked out of one is kept with it, for the arm last asked: a result that shows its
// slides one after another, or window by window, works it out once.
const envs = new WeakMap<DeckState, { readonly arm: string; readonly env: ViewEnv }>();

export function viewEnv(state: DeckState, ctx: Pick<DeckViewContext, "switches">): ViewEnv {
  const arm = JSON.stringify(ctx.switches);
  const had = envs.get(state);
  if (had?.arm === arm) return had.env;
  const env = envOf(state, ctx);
  envs.set(state, { arm, env });
  return env;
}

function envOf(state: DeckState, ctx: Pick<DeckViewContext, "switches">): ViewEnv {
  const classesOn = ctx.switches.classes && ctx.switches.view === "p_a";
  // Every paragraph of the deck is looked at for its class, which a plain view asks nothing of.
  let classed: Pick<ViewEnv, "classes" | "members"> | undefined;
  const byClass = (): Pick<ViewEnv, "classes" | "members"> => {
    if (classed !== undefined) return classed;
    const classes = textClasses(state.deck);
    classed = { classes, members: new Map(classes.members.map((m) => [unitKey(m.slideIndex, m.at, m.paragraph), m] as const)) };
    return classed;
  };
  return {
    state,
    bound: bindDeckAnchors(state.deck, state.anchors),
    classesOn,
    geometry: ctx.switches.geometry,
    get classes() {
      return byClass().classes;
    },
    shapes: classesOn ? shapeClasses(state.deck, new Set(byClass().classes.classes.map((c) => c.id))) : [],
    departures: classesOn ? deckDepartures(state.deck) : [],
    get members() {
      return byClass().members;
    },
    twins: notesTwins(state.deck),
  };
}

/** What a draft's results share whatever they show of it: every slide's geometry and flags. */
interface Survey {
  readonly env: ViewEnv;
  /** How many flags each slide holds, in presentation order. */
  readonly counts: readonly number[];
  /** Every slide's line, in presentation order. */
  readonly lines: readonly SlideLine[];
  geometry(index: number): ReadonlyMap<string, PieceGeometry>;
}
export interface Frame extends Omit<Survey, "counts"> {
  readonly header: DeckHeader;
}

function titleOf(slide: SlideModel): string | null {
  const t = slide.pieces.find(
    (p) => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle",
  );
  const words = t?.text?.paragraphs.filter(hasText).map(plainText) ?? [];
  return words.length === 0 ? null : words.join(" ");
}

/**
 * A slide's geometry with its look flags: a placeholder's off_layout and a chart's axis flags added, then every look flag
 * past `cap` in the read dropped. Slides are asked in order, every one before any is shown, so the cap keeps the
 * first slides' flags.
 */
type Geometry = ReadonlyMap<string, PieceGeometry>;
function lookBudget(state: DeckState, cap: number): (i: number, g: Geometry) => Geometry {
  let offs: ReadonlyMap<string, LookFlag> | null = null;
  let left = cap;
  return (i, g) => {
    offs ??= offLayout(state.deck);
    const slide = state.deck.slides[i];
    const axes =
      slide === undefined
        ? new Map<string, readonly LookFlag[]>()
        : chartAxisFlags(state.doc, slide);
    const kept = new Map<string, PieceGeometry>();
    for (const [k, v] of g) {
      const off = k.includes(".") ? undefined : offs.get(`${i}.${k}`);
      const added = [off, ...(axes.get(k) ?? [])].filter((f) => f !== undefined);
      const flags: DeckFlag[] = [];
      for (const f of [...v.flags, ...added]) {
        if (isLook(f) && left === 0) continue;
        if (isLook(f)) left -= 1;
        flags.push(f);
      }
      kept.set(k, { ...v, flags });
    }
    return kept;
  };
}

const surveys = new WeakMap<
  DeckState,
  { readonly arm: string; readonly fonts: DeckViewContext["fonts"]; readonly survey: Survey }
>();

function surveyOf(state: DeckState, ctx: DeckViewContext): Survey {
  const arm = JSON.stringify([ctx.switches, ctx.everyLook === true]);
  const had = surveys.get(state);
  if (had?.arm === arm && had.fonts === ctx.fonts) return had.survey;
  const survey = surveyed(state, ctx);
  surveys.set(state, { arm, fonts: ctx.fonts, survey });
  return survey;
}

function surveyed(state: DeckState, ctx: DeckViewContext): Survey {
  const env = viewEnv(state, ctx);
  const deck = state.deck;
  const done = new Map<number, ReadonlyMap<string, PieceGeometry>>();
  const looks = lookBudget(state, ctx.everyLook === true ? Number.POSITIVE_INFINITY : LOOK_CAP);
  const geometry = (i: number): ReadonlyMap<string, PieceGeometry> => {
    const hit = done.get(i);
    if (hit !== undefined) return hit;
    const slide = deck.slides[i];
    const g =
      slide === undefined || env.geometry !== "flags"
        ? new Map<string, PieceGeometry>()
        : looks(
            i,
            slideGeometry(deck, slide, i + 1, ctx.fonts, (path) =>
              env.bound.anchorOf(slide.key, path.length > 1 ? "member" : "piece", path),
            ),
          );
    done.set(i, g);
    return g;
  };
  const counts = deck.slides.map((_, i) => {
    let n = env.departures.filter(
      (d) => d.slideIndex === i && unitOf(env.bound, d) !== null,
    ).length;
    for (const g of geometry(i).values()) n += g.flags.length;
    return n;
  });
  const layoutName = (s: SlideModel): string =>
    deck.masters.flatMap((m) => m.layouts).find((l) => l.part === s.layout)?.name ?? "";
  const lines = deck.slides.map((s, i) => ({
    anchor: env.bound.anchorOf(s.key, "slide", []) as AnchorId,
    number: i + 1,
    layout: layoutName(s),
    title: titleOf(s),
    flags: counts[i] ?? 0,
  }));
  return { env, counts, lines, geometry };
}

export function deckFrame(
  state: DeckState,
  ctx: DeckViewContext,
  opts: { readonly allLayouts: boolean },
): Frame {
  const { env, counts, lines, geometry } = surveyOf(state, ctx);
  const header = deckHeader(
    {
      deck: state.deck,
      bound: env.bound,
      classes: env.classesOn ? env.classes : null,
      shapes: env.shapes,
      places: env.classesOn ? placeClasses(state.deck) : null,
      read: (p) => chartTexts(state.doc, p) !== null,
      properties: coreProps(state.doc),
      flagged: {
        count: counts.reduce((a, b) => a + b, 0),
        slides: counts.flatMap((n, i) => (n > 0 ? [i + 1] : [])),
      },
      allLayouts: opts.allLayouts,
    },
    ctx,
  );
  return { env, header, lines, geometry };
}
