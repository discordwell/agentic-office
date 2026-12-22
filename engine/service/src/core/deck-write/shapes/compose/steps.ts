// A composed timeline: a numbered marker per step on a line, each step's date under its marker at the largest size,
// down to the deck's floor for a card's words (pieces/house.ts), at which every date stays on one line, or, where that
// is too small to read across a room, at which each fits two, and what happens under the date, every step's text from
// one top (and bands of white sat above and below). A date that does not fit on one line wraps as its box wraps it, in as few lines as fit, and is never broken by hand: each date
// takes the room of the tallest as space after it (line-up.ts rooms), so the dates sit at the top of one row and the
// words under them start level. Where a step's words leave one short word alone on their last line, every step's take
// up to a point less, or a box a little wider, if that leaves fewer so. A step is a piece: its heading, label or first word is the date, its other words
// under it in the order written, then its chip's; `icon` or `number` fills its marker, else its place in order; its
// badge sits above its marker.
import type { Box, Emu, ShapeWords } from "@agentic-office/types";
import { roomShare, shortEnd, type BodyLayout } from "../../../fit/index.ts";
import { EMU_PER_SPC, measured, rooms, SLACK, type LineKit } from "../line-up.ts";
import type { Item } from "../told.ts";
import { cxnXml, spXml, type Para, type SpSpec } from "../xml.ts";
import { MARKER_GAP, markerSize, saidIn, wordsOf } from "./card.ts";
import { badgeAt, badgeH, decorOf, type DecorKit } from "./decor.ts";
import { box } from "./grid.ts";
import { BASE, floorAt, GAP, IN, pt } from "./looks.ts";
import { breaksIn, type PartAt } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import { oneLineSize } from "./widths.ts";

const UNDER = Math.round(0.14 * IN);

export interface StepsSized {
  readonly at: PartAt;
  readonly pieces: readonly Piece[];
  readonly k: number;
  readonly type: StepType;
  /** The most lines a date takes. */
  readonly dateLines: number;
  /** Each step's paragraphs' space after in hundredths of a point; null where a paragraph keeps its own. */
  readonly after: readonly (readonly (number | null)[])[];
  readonly marker: number;
  /** The room above the markers for the steps' badges; 0 when no step has one. */
  readonly badge: number;
  /** Every step's text box's height, the tallest's. */
  readonly text: number;
  readonly natural: number;
  /** A word of a step is wider than its column, and breaks inside itself. */
  readonly broken: boolean;
}

/** A step's date (its heading, else its label, else its first word), its other words in the order written, its chip's last. */
function stepWords(p: Piece): { readonly date: ShapeWords; readonly rest: readonly ShapeWords[] } {
  const words = wordsOf(p.s, p.slots, false).map((w) => ({
    part: w.part,
    said: saidIn(p.s, p.slots, w),
  }));
  const heading = words.findIndex((w) => w.part === "heading");
  const label = words.findIndex((w) => w.part === "label");
  const at = heading >= 0 ? heading : Math.max(0, label);
  const rest = words.filter((_, i) => i !== at).map((w) => w.said);
  return {
    date: words[at]?.said ?? { text: "" },
    rest: p.slots.chip === null ? rest : [...rest, p.slots.chip],
  };
}

const column = (at: PartAt, n: number): number => at.w / n;

/** The size in points at which a step's words are read across a room: a date takes a second line before it goes lower. */
const ROOM = 18;

/** A date's words on two lines, parted where the longer is shortest; as it is where it is one word. */
function halves(date: string): string[] {
  const words = date.trim().split(/\s+/u);
  const cuts = words.slice(1).map((_, i) => [words.slice(0, i + 1).join(" "), words.slice(i + 1).join(" ")]);
  const longer = (c: readonly string[]): number => Math.max(...c.map((x) => x.length));
  return cuts.reduce((best, c) => (longer(c) < longer(best) ? c : best), [date]);
}

/** The largest size every date stays on one line at, or on two where one is too small for a room; `floor` at least. */
function dateSize(face: string, dates: readonly string[], width: number, most: number, floor: number): number {
  const one = oneLineSize(face, dates, width, true, most);
  const two = one >= ROOM ? one : Math.min(ROOM, oneLineSize(face, dates.flatMap(halves), width, true, most));
  return Math.max(floor, one, two);
}

/** What every step's text is set at: its date's size and its other words', in points, and the space between boxes. */
interface StepType {
  readonly datePt: number;
  readonly textPt: number;
  readonly gap: number;
}

/** What is tried, in this order, so that no step's words end on one short word: points less, and a share of GAP. */
const TRIES: readonly (readonly [number, number])[] = [
  [0, 1],
  [0.5, 1],
  [1, 1],
  [0, 0.5],
  [0.5, 0.5],
  [1, 0.5],
];

function stepSpec(
  p: Piece,
  k: number,
  type: StepType,
  b: Box,
  id: number,
  after: readonly (number | null)[] = [],
): SpSpec {
  const { date, rest } = stepWords(p);
  const own: Para[] = [
    { ...date, sizePt: type.datePt, bold: true, color: p.tone.strong, align: "ctr" },
    ...rest.map((said): Para => ({
      ...said,
      sizePt: type.textPt,
      bold: false,
      color: p.tone.text,
      align: "ctr",
      before: Math.round(pt(4, k) * 100),
    })),
  ];
  const paras = own.map((q, i): Para => {
    const a = after[i] ?? null;
    return a === null ? q : { ...q, after: a };
  });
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

/**
 * Each step's date given the room of the tallest date as space after it, so the words under every date start level,
 * and the height of the tallest step's text with that room, sized so its fit says fits.
 */
function leveled(ls: readonly BodyLayout[]): Pick<StepsSized, "after" | "text"> {
  const r = rooms(ls, (i) => i === 0);
  const text = Math.max(
    ...ls.map((l, j) => {
      const added = (r.after[j] ?? []).reduce<number>(
        (sum, a, i) => sum + (a === null ? 0 : a * EMU_PER_SPC - (l.spacing[i]?.[1] ?? 0)),
        0,
      );
      return Math.ceil((l.needs + added) / roomShare(l)) + SLACK;
    }),
  );
  return { after: r.after, text };
}

/**
 * The steps' texts at the first of TRIES that leaves the fewest of them on one short word, measured; or why they could
 * not be. Their words go no lower than `floor`.
 */
function laidSteps(
  kit: LineKit,
  pieces: readonly Piece[],
  k: number,
  col: number,
  own: Pick<StepType, "datePt" | "textPt"> & { readonly floor: number },
): { readonly ls: readonly BodyLayout[]; readonly type: StepType } | string {
  let best: { readonly ls: readonly BodyLayout[]; readonly type: StepType; readonly alone: number } | null = null;
  for (const [less, share] of TRIES) {
    const textPt = own.textPt - less;
    if (less > 0 && textPt < own.floor) continue;
    const type = { datePt: own.datePt, textPt, gap: GAP * share };
    const specs = pieces.map((p, i) => stepSpec(p, k, type, box(0, 0, col - type.gap, 4 * IN), 2 + i));
    const ls = measured(kit, specs);
    if (typeof ls === "string") return ls;
    const alone = specs.reduce(
      (n, s, i) => n + s.paras.filter((q, j) => j > 0 && shortEnd(q.text, ls[i]?.counts[j] ?? []) !== null).length,
      0,
    );
    if (best === null || alone < best.alone) best = { ls, type, alone };
    if (alone === 0) break;
  }
  return best ?? "no step";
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
  const floor = floorAt(kit.w, k);
  const dates = pieces.map((p) => stepWords(p).date.text);
  const datePt = dateSize(face, dates, width, pt(BASE.step, k), floor);
  const textPt = Math.min(Math.max(pt(BASE.text - 1, k), Math.min(floor, pt(BASE.text, k))), datePt);
  const laid = laidSteps(kit, pieces, k, column(at, n), { datePt, textPt, floor });
  if (typeof laid === "string") return laid;
  const { ls, type } = laid;
  const { after, text } = leveled(ls);
  const marker = markerSize(k);
  const badge = pieces.some((p) => p.slots.badge !== null) ? badgeH(k) + MARKER_GAP(k) : 0;
  return {
    at,
    pieces,
    k,
    type,
    dateLines: Math.max(...ls.map((l) => l.lines[0] ?? 1)),
    after,
    marker,
    badge,
    text,
    natural: badge + marker + UNDER + text,
    broken: breaksIn(ls, (i) => {
      const { date, rest } = stepWords(pieces[i] as Piece);
      return [date, ...rest];
    }),
  };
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
      textPt: s.type.textPt,
      statPt: 0,
      tone,
      fill: p.fill,
      colors: [],
      markerLeft: false,
      tight: false,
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
      chipBeside: false,
      lead: 0,
    };
    const own = { ...slots, badge: null, bar: null };
    const k = kits[i] ?? kit;
    const at = { cx: centre(i), y: top0, most: col - GAP };
    return [...badgeAt(k, slots, look, at), ...decorOf(k, own, look, card, frame)];
  });
  const texts = s.pieces.map((p, i) => {
    const w = col - s.type.gap;
    const b = box(centre(i) - w / 2, top + s.marker + UNDER, w, s.text);
    const sp = stepSpec(p, s.k, s.type, b, kit.id(), s.after[i]);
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
