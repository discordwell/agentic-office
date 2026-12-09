// A composed timeline: a numbered marker per step on a line, each step's date under its marker at the largest size,
// down to the deck's floor for a card's words (pieces/house.ts), at which every date stays on one line, and what
// happens under the date, every step's text from one top, so the dates sit level and none breaks (and bands of white
// sat above and below). A step is a piece: its heading, label or first word is the date, its other words under it in
// the order written, then its chip's; `icon` or `number` fills its marker, else its place in order; its badge sits
// above its marker.
import type { Box, Emu } from "@agentic-office/types";
import type { BodyLayout } from "../../../fit/index.ts";
import { fitted, measured, type LineKit } from "../line-up.ts";
import type { Item } from "../told.ts";
import { cxnXml, spXml, type Para, type SpSpec } from "../xml.ts";
import { houseFloor } from "../../../pieces/house.ts";
import { MARKER_GAP, markerSize, wordsOf } from "./card.ts";
import { badgeAt, badgeH, decorOf, type DecorKit } from "./decor.ts";
import { box } from "./grid.ts";
import { BASE, GAP, IN, pt } from "./looks.ts";
import type { PartAt } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import { oneLineSize } from "./widths.ts";

const UNDER = Math.round(0.14 * IN);

export interface StepsSized {
  readonly at: PartAt;
  readonly pieces: readonly Piece[];
  readonly k: number;
  readonly datePt: number;
  readonly marker: number;
  /** The room above the markers for the steps' badges; 0 when no step has one. */
  readonly badge: number;
  /** Every step's text box's height, the tallest's. */
  readonly text: number;
  readonly natural: number;
}

/** A step's date (its heading, else its label, else its first word), its other words in the order written, its chip's last. */
function stepWords(p: Piece): { readonly date: string; readonly rest: readonly string[] } {
  const words = wordsOf(p.s, p.slots, false).map((w) => ({
    part: w.part,
    text: w.part === "text" ? (p.s.paragraphs[w.i]?.text ?? "") : (p.slots[w.part] ?? ""),
  }));
  const heading = words.findIndex((w) => w.part === "heading");
  const label = words.findIndex((w) => w.part === "label");
  const at = heading >= 0 ? heading : Math.max(0, label);
  const rest = words.filter((_, i) => i !== at).map((w) => w.text);
  return {
    date: words[at]?.text ?? "",
    rest: p.slots.chip === null ? rest : [...rest, p.slots.chip],
  };
}

const column = (at: PartAt, n: number): number => at.w / n;

function stepSpec(p: Piece, k: number, datePt: number, b: Box, id: number): SpSpec {
  const { date, rest } = stepWords(p);
  const paras: Para[] = [
    { text: date, sizePt: datePt, bold: true, color: p.tone.strong, align: "ctr" },
    ...rest.map((text): Para => ({
      text,
      sizePt: Math.min(pt(BASE.text - 1, k), datePt),
      bold: false,
      color: p.tone.text,
      align: "ctr",
      before: Math.round(pt(4, k) * 100),
    })),
  ];
  return {
    id,
    name: `TextBox ${id - 1}`,
    prst: "rect",
    box: b,
    fill: "none",
    line: null,
    paras,
    anchor: "t",
    textBox: true,
    insets: { l: 0, t: 0, r: 0, b: 0 },
  };
}

/** The timeline part at scale k, its texts measured; or why they could not be. */
export function stepsNeeds(
  kit: LineKit,
  at: PartAt,
  pieces: readonly Piece[],
  k: number,
  face: string,
): StepsSized | string {
  const n = pieces.length;
  const width = column(at, n) - GAP;
  const datePt = Math.max(
    houseFloor(kit.w.state.deck),
    oneLineSize(
      face,
      pieces.map((p) => stepWords(p).date),
      width,
      true,
      pt(BASE.step, k),
    ),
  );
  const b = box(0, 0, width, 4 * IN);
  const specs = pieces.map((p, i) => stepSpec(p, k, datePt, b, 2 + i));
  const ls = measured(kit, specs);
  if (typeof ls === "string") return ls;
  const text = Math.max(...ls.map((l: BodyLayout) => fitted(l)));
  const marker = markerSize(k);
  const badge = pieces.some((p) => p.slots.badge !== null) ? badgeH(k) + MARKER_GAP(k) : 0;
  return { at, pieces, k, datePt, marker, badge, text, natural: badge + marker + UNDER + text };
}

/** The timeline drawn at `top`: lines between the markers, the markers and badges, then each step's text box. */
export function stepsItems(s: StepsSized, top0: number, kits: readonly DecorKit[]): Item[] {
  const n = s.pieces.length;
  const kit = kits[0] as DecorKit;
  const top = top0 + s.badge;
  const col = column(s.at, n);
  const centre = (i: number): number => s.at.x + col * i + col / 2;
  const half = s.marker / 2;
  const lines: Item[] = [];
  for (let i = 0; i + 1 < n; i++) {
    const from = centre(i) + half + 0.08 * IN;
    const b = { ...box(from, top + half, centre(i + 1) - half - 0.08 * IN - from, 0), h: 0 as Emu };
    const id = kit.id();
    const xml = cxnXml(kit.x, {
      id,
      name: `Straight Connector ${id - 1}`,
      box: b,
      line: { ref: "accent1", mod: "muted" },
      arrow: false,
      w: 19_050,
    });
    lines.push({ xml, box: b, label: "line", texts: [], id });
  }
  const markers = s.pieces.flatMap((p, i) => {
    const slots = {
      ...p.slots,
      number: p.slots.icon === null ? (p.slots.number ?? String(i + 1)) : null,
    };
    const tone = p.s.fill === null ? p.tone : { ...p.tone, marker: p.fill };
    const look = {
      k: s.k,
      statPt: 0,
      tone,
      fill: p.fill,
      colors: [],
      markerLeft: false,
      list: false,
      side: 0,
    };
    const card = box(centre(i) - half, top, s.marker, s.marker);
    const frame = {
      pad: 0,
      vpad: 0,
      top: 0,
      left: 0,
      right: 0,
      bottom: 0,
      marker: s.marker,
      bars: 0,
      chip: 0,
    };
    const own = { ...slots, badge: null, bar: null };
    const k = kits[i] ?? kit;
    const at = { cx: centre(i), y: top0, most: col - GAP };
    return [...badgeAt(k, slots, look, at), ...decorOf(k, own, look, card, frame)];
  });
  const texts = s.pieces.map((p, i) => {
    const b = box(centre(i) - (col - GAP) / 2, top + s.marker + UNDER, col - GAP, s.text);
    const sp = stepSpec(p, s.k, s.datePt, b, kit.id());
    return {
      xml: spXml(kit.x, sp),
      box: b,
      label: "text box",
      texts: sp.paras.map((q) => q.text),
      id: sp.id,
      sp,
    };
  });
  return [...lines, ...markers, ...texts];
}
