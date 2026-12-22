// The words of a slide's places, its title, text, date, footer and number, that state no colour of their own, on a
// background of the slide's own. Where the colour their layout gives cannot be read on it, the place's own list style
// takes the slide's text or background colour, whichever reads there, as a new text box and a new line take it; the
// next background, or none, takes that off again. A date, footer or number holds its layout's colour in its runs too
// (new-slide.ts), so theirs change with it. A colour a run states stays, and so does a place that stands on a fill or a
// picture, which a background does not reach.
import type { ColorValue, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId } from "@agentic-office/types";
import { contrast } from "../../checks/sheet-look.ts";
import { FILLS, readEl, RPR_KIDS, withKid, writeEl } from "../../deck-write/el.ts";
import { backgroundOf, drawnRgb, leastFor, rgbOf, textOver, type OnDeck } from "../../deck-write/shapes/paint.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { drawsAt, filledOf, ownAffine } from "../../fit/index.ts";
import {
  effectivePara,
  givenRun,
  layoutOf,
  masterOf,
  matchPlaceholder,
  placeholderName,
  type DeckModel,
  type PieceModel,
  type SlideModel,
  type TextBody,
} from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { paintXml } from "../look/sets.ts";
import type { LevelEdit } from "../look/work.ts";
import { levelSplices } from "../look/write-lists.ts";
import { fault, type SlideChain } from "./chain.ts";
import { placeColour } from "./foot-colour.ts";
import { FOOTERS } from "./new-slide.ts";

type Ink = "tx1" | "bg1";
/** The levels of a text place a person's lists use; a title, a date, a footer and a number have one. */
const LEVELS = [1, 2, 3, 4, 5];
const ONE: ReadonlySet<string> = new Set(["title", "ctrTitle", ...FOOTERS]);

const inkIn = (c: ColorValue | undefined): Ink | null =>
  c !== undefined && "slot" in c && c.mods.length === 0 && (c.slot === "tx1" || c.slot === "bg1") ? c.slot : null;

const flat = (p: PieceModel): PieceModel[] => [p, ...p.children.flatMap(flat)];

/** Whether a piece draws a fill or a picture at a point of the slide. */
function coversAt(q: PieceModel, x: number, y: number): boolean {
  const fill = q.fill === "inherited" ? (q.style?.fill ?? "none") : q.fill;
  if (q.hidden || q.kind === "group" || (q.kind !== "picture" && fill === "none")) return false;
  const { box, xfrm } = q;
  if (x < box.x || x > box.x + box.w || y < box.y || y > box.y + box.h) return false;
  const drawn = xfrm === null ? null : filledOf(q, { x: 0, y: 0, w: xfrm.cx, h: xfrm.cy }, ownAffine(xfrm));
  return drawn === null || drawsAt(drawn, x, y);
}

/** Whether the words of the slide's place `at` stand on its background: no fill of its own, no piece drawn under them. */
function onGround(deck: DeckModel, slide: SlideModel, at: number, p: PieceModel): boolean {
  const [layout, master] = [layoutOf(deck, slide), masterOf(deck, slide)];
  const from = p.placeholder === null ? null : matchPlaceholder(layout, master, p.placeholder);
  const own = [p.fill, from?.layout?.fill, from?.master?.fill].find((f) => f !== undefined && f !== "inherited");
  if (own !== undefined && own !== "none") return false;
  const drawn = (ps: readonly PieceModel[] | undefined): PieceModel[] => (ps ?? []).filter((q) => q.placeholder === null).flatMap(flat);
  const below = [
    ...slide.pieces.slice(0, at).flatMap(flat),
    ...(slide.showMasterShapes ? drawn(layout?.shapes) : []),
    ...(slide.showMasterShapes && layout?.showMasterShapes !== false ? drawn(master?.shapes) : []),
  ];
  const { align } = effectivePara(deck, slide, { piece: [at] }, 0);
  const starts = align === "ctr" ? 1 / 2 : align === "r" ? 5 / 6 : 1 / 6;
  const y = p.box.y + p.box.h / 2;
  return ![1 / 2, starts].some((share) => below.some((q) => coversAt(q, p.box.x + p.box.w * share, y)));
}

/** The ink the words of a level take on the ground: none where the colour their layout gives reads there. */
function wanted(w: OnDeck, slide: SlideModel, at: number, level: number, ground: string): Ink | null {
  const given = givenRun(w.state.deck, slide, { piece: [at] }, level);
  if (given === null || contrast(given.color.rgb, ground) >= leastFor(given.sizePt, given.bold)) return null;
  const { ref } = textOver(w, slide, ground);
  const rgb = rgbOf(w, slide, { ref });
  return rgb !== null && contrast(rgb, ground) > contrast(given.color.rgb, ground) ? (ref as Ink) : null;
}

const SOLID = /<(?:\w+:)?solidFill>[\s\S]*?<\/(?:\w+:)?solidFill>/u;

/** The colour the runs of a date, footer or number hold, `was` their layout's or an ink, put to `ink`, or to their layout's. */
function footRuns(t: XmlTokens, body: TextBody, was: (c: ColorValue) => boolean, ink: Ink | null, its: string): XmlSplice[] {
  const a = prefixFor(t, A);
  const pfx = a === null ? "" : `${a}:`;
  const xml = ink === null ? (SOLID.exec(its)?.[0] ?? null) : paintXml(pfx, { ref: ink });
  return body.paragraphs.flatMap((p) =>
    p.runs.flatMap((r) => {
      const rPr = r.kind === "math" || r.props.color === undefined || !was(r.props.color) ? undefined : kid(t, r.src.token, "rPr", A);
      if (rPr === undefined) return [];
      const el = withKid(readEl(t, rPr), FILLS, A, xml === null ? null : { local: "solidFill", xml }, RPR_KIDS);
      return [{ ...elementRange(t, rPr), text: writeEl(el) }];
    }),
  );
}

interface Inked {
  readonly splices: readonly XmlSplice[];
  readonly ink: Ink | null;
}

/** What puts a place's words in the ink that reads on `ground`, or back in their layout's for null; null for nothing. */
function placeInk(w: OnDeck, slide: SlideModel, at: number, p: PieceModel, ground: string | null): Inked | null {
  const { text, placeholder } = p;
  if (text === null || placeholder === null || p.hidden) return null;
  const [t, foot] = [w.plan.tokens(slide.part), FOOTERS.has(placeholder.type)];
  const first = text.lstStyle?.get(1)?.defRun?.color;
  const held = inkIn(first);
  const given = givenRun(w.state.deck, slide, { piece: [at] }, 1)?.color.rgb ?? null;
  const its = (c: ColorValue): boolean => (held !== null && inkIn(c) === held) || drawnRgb(w, slide, c) === given;
  const runs = text.paragraphs.flatMap((x) => x.runs.flatMap((r) => (r.kind === "field" || (r.kind === "text" && r.text.trim() !== "") ? [r.props.color] : [])));
  const states = (c: ColorValue | undefined): boolean => c !== undefined && !(foot && its(c));
  if (runs.length > 0 && runs.every(states) && held === null) return null;
  if (ground !== null && !onGround(w.state.deck, slide, at, p)) return null;
  const list = kid(t, text.src.token, "lstStyle", A);
  const where = list === undefined ? { body: text.src.token } : { list };
  const edits = (ONE.has(placeholder.type) ? [1] : LEVELS).flatMap((level): LevelEdit[] => {
    const own = text.lstStyle?.get(level)?.defRun?.color;
    const has = inkIn(own);
    if (own !== undefined && has === null) return [];
    const ink = ground === null ? null : wanted(w, slide, at, level, ground);
    return ink === has ? [] : [{ part: slide.part, at: where, level, set: { run: { color: ink === null ? null : { ref: ink } }, para: {} } }];
  });
  if (edits.length === 0) return null;
  const ink = ground === null ? null : wanted(w, slide, at, 1, ground);
  const layout = layoutOf(w.state.deck, slide);
  const master = masterOf(w.state.deck, slide);
  const colour = !foot || layout === null || master === null ? "" : placeColour(w.plan, master, layout, placeholder.type);
  return { splices: [...levelSplices(t, edits), ...(foot ? footRuns(t, text, its, ink, colour) : [])], ink };
}

const listed = (xs: readonly string[]): string => (xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** What a background's op says of the places it wrote in another colour: the words a receipt puts beside it. */
function saidOf(names: readonly string[], ink: Ink | null): string {
  const are = names.length === 1 ? ["states", "is"] : ["state", "are"];
  return ink === null
    ? `its ${listed(names)} ${are[1]} in ${names.length === 1 ? "its layout's colour" : "their layout's colours"} again`
    : `its ${listed(names)}, which ${are[0]} no colour, ${are[1]} written in ${ink}, which reads on it`;
}

/** The start of the sentence a slide's background says of its places. */
export const groundSays = (slide: AnchorId | string): string => `background {${slide}}: `;

/**
 * Puts the words of a slide's places that state no colour in the ink that reads on the background the slide draws, or,
 * `back`, in their layout's, and gives what the receipt says of it. A background that is no one colour changes none.
 */
export function inkPlaces(chain: SlideChain, anchor: AnchorId, id: OpId, back: boolean): RefusalReason | readonly string[] {
  const bound = chain.bound();
  const node = bound.nodeOf(anchor);
  const slide = chain.state.deck.slides.find((s) => s.key === node?.slide);
  if (slide === undefined) return fault(`the slide {${anchor}}`);
  const w: OnDeck = { state: chain.state, plan: chain.plan() };
  const ground = back ? null : backgroundOf(w, slide);
  if (ground === null && !back) return [];
  const done = slide.pieces.flatMap((p, at) => {
    const inked = placeInk(w, slide, at, p, ground);
    const a = inked === null ? null : bound.anchorOf(slide.key, "piece", [at]);
    return inked === null || a === null ? [] : [{ ...inked, p, a, name: placeholderName(chain.state.deck, slide, p) }];
  });
  if (done.length === 0) return [];
  for (const x of done) for (const s of x.splices) w.plan.splice(slide.part, s);
  const step = chain.step(w.plan);
  if (!step.ok) return step.reason;
  for (const x of done) chain.name({ op: id, anchor: x.a, kind: "piece", box: null });
  const shown = done.filter((x) => x.p.text?.paragraphs.some((q) => q.runs.some((r) => r.kind === "field" || (r.kind === "text" && r.text.trim() !== ""))) === true);
  return (["bg1", "tx1", null] as const).flatMap((ink) => {
    const names = [...new Set(shown.flatMap((x) => (x.ink === ink && x.name !== null ? [x.name as string] : [])))];
    return names.length === 0 ? [] : [`${groundSays(anchor)}${saidOf(names, ink)}`];
  });
}
