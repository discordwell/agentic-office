// A composed timeline: a numbered marker per step on a line, each step's date under its marker at the largest size,
// down to the deck's floor for a card's words (pieces/house.ts), at which every date stays on one line, and what
// happens under the date, every step's text from one top, so the dates sit level and none breaks (and bands of white
// sat above and below). Where the floor leaves some dates on more lines than others, every date is broken into the
// most lines any takes, as evenly as its words allow, so the words under them start level too. A step is a piece:
// its heading, label or first word is the date, its other words under it in the order written, then its chip's;
// `icon` or `number` fills its marker, else its place in order; its badge sits above its marker.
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
import { lineWidth, ONE_LINE, oneLineSize } from "./widths.ts";

const UNDER = Math.round(0.14 * IN);

export interface StepsSized {
  readonly at: PartAt;
  readonly pieces: readonly Piece[];
  /** Each step's date as drawn, ↵ where it is broken. */
  readonly dates: readonly string[];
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

/** How many lines a run of words takes, each line holding the words that fit it, as a box wraps them. */
function linesOf(words: readonly string[], fits: (line: string) => boolean): number {
  let n = 1;
  let line = "";
  for (const w of words) {
    const next = line === "" ? w : `${line} ${w}`;
    if (line !== "" && !fits(next)) {
      n++;
      line = w;
    } else line = next;
  }
  return n;
}

/** The words in `n` lines whose widest is the narrowest; null when there are fewer words than lines. */
function evenLines(
  words: readonly string[],
  n: number,
  width: (line: string) => number,
): string[] | null {
  if (n === 1) return words.length === 0 ? null : [words.join(" ")];
  let best: string[] | null = null;
  const widest = (ls: readonly string[]): number => Math.max(...ls.map(width));
  for (let k = 1; k <= words.length - n + 1; k++) {
    const rest = evenLines(words.slice(k), n - 1, width);
    const lines = rest === null ? null : [words.slice(0, k).join(" "), ...rest];
    if (lines !== null && (best === null || widest(lines) < widest(best))) best = lines;
  }
  return best;
}

/**
 * The dates as drawn at `datePt` in `room`: as written where each takes as many lines as the others, else each broken
 * with ↵ into the most lines any takes, as evenly as its words allow, so a row of dates wraps alike.
 */
function evenDates(face: string, dates: readonly string[], room: number, datePt: number): string[] {
  const width = (line: string): number => lineWidth(face, line, { bold: true, pt: datePt });
  const fits = (line: string): boolean => width(line) <= room * ONE_LINE;
  const words = dates.map((d) => d.split(" ").filter((w) => w !== ""));
  const counts = words.map((w) => linesOf(w, fits));
  const most = Math.max(...counts);
  if (dates.some((d) => d.includes("↵")) || counts.every((c) => c === most)) return [...dates];
  return words.map((w, i) => evenLines(w, most, width)?.join("↵") ?? dates[i] ?? "");
}

function stepSpec(p: Piece, k: number, datePt: number, b: Box, id: number, date: string): SpSpec {
  const { rest } = stepWords(p);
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
  const written = pieces.map((p) => stepWords(p).date);
  const datePt = Math.max(
    houseFloor(kit.w.state.deck),
    oneLineSize(face, written, width, true, pt(BASE.step, k)),
  );
  const dates = evenDates(face, written, width, datePt);
  const b = box(0, 0, width, 4 * IN);
  const specs = pieces.map((p, i) => stepSpec(p, k, datePt, b, 2 + i, dates[i] ?? ""));
  const ls = measured(kit, specs);
  if (typeof ls === "string") return ls;
  const text = Math.max(...ls.map((l: BodyLayout) => fitted(l)));
  const marker = markerSize(k);
  const badge = pieces.some((p) => p.slots.badge !== null) ? badgeH(k) + MARKER_GAP(k) : 0;
  return {
    at,
    pieces,
    dates,
    k,
    datePt,
    marker,
    badge,
    text,
    natural: badge + marker + UNDER + text,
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
    const sp = stepSpec(p, s.k, s.datePt, b, kit.id(), s.dates[i] ?? "");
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
