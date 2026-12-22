// add_drawing: a drawing typed as SVG (core/drawing) on a slide, as native shapes in one named group with its alt text,
// in the box the call sends, the empty content placeholder's place, which it then takes, or the largest part of the
// slide's content area left free. A unit is a point where it names no area of its own; an area it names, or shapes past
// the box, are drawn at the scale at which all of it is inside. Words are in the face the slide's own words have.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddDrawing, Box, OpId } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { partsBounds, readSvg, type Drawing, type Page, type Area } from "../../drawing/index.ts";
import { A, P } from "../../pml/xml.ts";
import { clearOf, crowdedBy, placeOf, type Placed } from "../content-area.ts";
import { deletePiece } from "../delete.ts";
import { lookNear } from "../near-look.ts";
import { slideLang } from "../shapes/add.ts";
import { backgroundOf, rgbOf, SLOTS, textOver, theme } from "../shapes/paint.ts";
import { bodyFace } from "../shapes/compose/widths.ts";
import type { Px } from "../shapes/xml.ts";
import { wrongUnit } from "../target.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { groupOf } from "./group.ts";
import type { Brush } from "./xml.ts";

const EMU_PER_PT = 12_700;
/** Shapes this far past their area, as a share of it, are drawn where they are: a line's own width, a letter's tail. */
const SLACK = 0.015;
/** A drawing with no box of its own goes on a slide with less free space than it was typed for down to this scale. */
const LEAST = 0.7;
/** The size of the words whose face a drawing's words take. */
const WORDS_PT = 16;

const invalid = (index: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

/** The face the slide's words have near a drawing's size; null for the theme's body face. */
function faceOn(w: DeckWork, at: Placed): string | null {
  const ref = lookNear(w, at.slide.slide, WORDS_PT).look.face?.ref;
  return ref !== undefined && "name" in ref ? ref.name : null;
}

/** What reading a drawing needs of the slide: its box's size in points, and its face's widths. */
function pageOf(w: DeckWork, at: Placed, face: string | null, sent: Box | null): Page {
  const name = face ?? bodyFace(w, at.slide.slide);
  const plain = w.ctx.fonts.face(name, false, false, null).metrics;
  return {
    size: sent === null ? null : { w: sent.w / EMU_PER_PT, h: sent.h / EMU_PER_PT },
    ascent: plain.winAscent / plain.unitsPerEm,
    measure: (r) => {
      const m = w.ctx.fonts.face(name, r.bold, r.italic, null).metrics;
      const units = [...r.text].reduce((s, c) => s + (m.advance(c.codePointAt(0) ?? 32) ?? m.unitsPerEm * 0.6), 0);
      return (units / m.unitsPerEm) * r.size;
    },
  };
}

/** The area that holds all a drawing draws: the one it names or is given, let out to the shapes past it. */
function areaOf(d: Drawing, given: Area | null): Area {
  const drawn = partsBounds(d.parts) ?? { x: 0, y: 0, w: 1, h: 1 };
  if (given === null) return drawn;
  const past = (over: number, of: number): number => (over > SLACK * of ? over : 0);
  const left = past(given.x - drawn.x, given.w);
  const top = past(given.y - drawn.y, given.h);
  const right = past(drawn.x + drawn.w - given.x - given.w, given.w);
  const foot = past(drawn.y + drawn.h - given.y - given.h, given.h);
  return { x: given.x - left, y: given.y - top, w: given.w + left + right, h: given.h + top + foot };
}

/** Where a unit of the drawing falls on the slide: `area` whole and in the middle of the box, never larger than typed. */
function scaled(area: Area, box: Box, most: number): Pick<Brush, "k" | "dx" | "dy"> {
  const k = Math.min(box.w / Math.max(area.w, 1e-6), box.h / Math.max(area.h, 1e-6), most);
  return {
    k,
    dx: box.x + (box.w - area.w * k) / 2 - area.x * k,
    dy: box.y + (box.h - area.h * k) / 2 - area.y * k,
  };
}

const mixed = (top: string, under: string, alpha: number): string =>
  [0, 2, 4]
    .map((i) => {
      const [a, b] = [top, under].map((h) => Number.parseInt(h.slice(i, i + 2), 16));
      return Math.round((a ?? 0) * alpha + (b ?? 0) * (1 - alpha)).toString(16).padStart(2, "0");
    })
    .join("")
    .toUpperCase();

/** The slide's colours as a drawing's shapes and words use them. */
function coloursOf(w: DeckWork, at: Placed): Pick<Brush, "slotOf" | "over"> {
  const slide = at.slide.slide;
  const colors = theme(w, slide);
  return {
    slotOf: (rgb) => SLOTS.find((s) => colors?.[s]?.toUpperCase() === rgb) ?? null,
    over: (fill) => {
      const under = backgroundOf(w, slide);
      const own = fill === null ? null : "rgb" in fill.color ? fill.color.rgb : rgbOf(w, slide, fill.color);
      const rgb = fill === null || own === null ? under : fill.alpha < 1 && under !== null ? mixed(own, under, fill.alpha) : own;
      return { color: textOver(w, slide, rgb), alpha: 1 };
    },
  };
}

/** What the receipt's line of a drawing made smaller says of it, before its scale. */
export const SCALED = "drawn smaller to stay inside its box, at";

const inches = (e: number): string => (e / 914_400).toFixed(2);

/** Where the drawing goes, or the refusal of a slide that has no place for it. */
function placeFor(w: DeckWork, op: AddDrawing, index: number): Placed | RefusalReason {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const at = placeOf(w, r.value, op.area);
  if (at === "wrong") return wrongUnit(r.value, "a slide, or an empty content placeholder of one", null);
  if (at === "none")
    return invalid(index, "at", "the slide has no content area", 'a box in inches: {"x":0.9,"y":2,"w":11.5,"h":4}');
  return op.area === null ? clearOf(w, at, index) : at;
}

/** The slide's prefixes and language. */
function prefixesOf(w: DeckWork, at: Placed): Px | null {
  const part = at.slide.slide.part;
  const t = w.plan.tokens(part);
  const [p, a] = [prefixFor(t, P), prefixFor(t, A)];
  return p === null || a === null ? null : { p: `${p}:`, a: `${a}:`, lang: slideLang(w, part) };
}

export function planAddDrawing(w: DeckWork, op: AddDrawing, index: number, id: OpId): RefusalReason | null {
  const at = placeFor(w, op, index);
  if ("code" in at) return at;
  const x = prefixesOf(w, at);
  if (x === null) return { code: "core_fault", guard: "post_write_check", id: `prefixes of ${at.slide.slide.part}` };
  const face = faceOn(w, at);
  const page = pageOf(w, at, face, op.area);
  const read = readSvg(op.svg, page);
  if (!read.ok) return invalid(index, "svg", `line ${read.line}: ${read.why}`, "SVG elements, each closed, such as <rect x=\"0\" y=\"0\" width=\"60\" height=\"40\" fill=\"accent1\"/>");
  const d = read.drawing;
  const given = d.view ?? (page.size === null ? null : { x: 0, y: 0, ...page.size });
  const area = areaOf(d, given);
  const scale = scaled(area, at.box, d.view === null ? EMU_PER_PT : Number.POSITIVE_INFINITY);
  const smaller = d.view === null ? scale.k / EMU_PER_PT : 1;
  const [wide, tall] = [area.w * EMU_PER_PT, area.h * EMU_PER_PT];
  if (at.narrowed && smaller < LEAST) return crowdedBy(at.box, index, "the drawing", tall, wide);
  const brush: Brush = { x, ...scale, ...coloursOf(w, at), face, ascent: page.ascent };
  if (at.placeholder !== null) {
    const gone = deletePiece(w, at.placeholder, index, id, !at.ph);
    if (gone !== null) return gone;
  }
  const n = groupOf({ w, slide: at.slide.slide, brush, op: id }, d, op);
  const drawn = smaller < 1 - SLACK ? `, ${SCALED} ${Math.round(smaller * 100)}%: as typed it needs w ${inches(wide)} h ${inches(tall)}` : "";
  w.facts.said.push(
    `drawing {${n.anchor}} of ${n.shapes} shape${n.shapes === 1 ? "" : "s"} added on slide ${w.slideNumber(at.slide.slide)} ${at.where}, x ${inches(n.box.x)} y ${inches(n.box.y)} w ${inches(n.box.w)} h ${inches(n.box.h)}${drawn}`,
    ...d.left.map((l) => `line ${l.line} of the drawing: ${l.what}`),
  );
  return null;
}

