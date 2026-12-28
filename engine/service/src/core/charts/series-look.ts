// A series' colour when a chart_data op adds or takes out a series. By series: each kept series keeps its colour and
// a new one takes the c:idx, look and colour of a series the op took out. Past the old count, a new series takes the
// first palette colour a person tells from every other series' (shades.ts). A new series copies the look of the series that held its place.
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { attr, bool, descendants, int, kid } from "../sml/xml.ts";
import { drawsLine, ownColour, scatters, seriesColours, shades, type Colour, type Palette } from "./colours.ts";
import type { ChartRead } from "./model.ts";
import { OFFICE_GROUND } from "./paint.ts";
import { atPlace, placeOf, type AtPlace, type PointsFrom } from "./points.ts";
import { A, C15, CHART } from "./read.ts";
import { hexOf, pickColour, SHADES, type Ground } from "./shades.ts";

export interface NewLook {
  readonly idx: number;
  /** null: automatic, no fill written. */
  readonly colour: Colour | null;
  /** The series whose look it copies: the one it takes the place of, else a kept one beside it or the last. */
  readonly tpl: number;
}
export interface ColourPlan {
  /** One per new series, in the order they are written. */
  readonly fresh: readonly NewLook[];
  /** Kept series given the colour they drew with as their own. */
  readonly kept: readonly XmlSplice[];
}
/** "position": the nth series takes the nth's colour; "series": each series keeps its own. */
export type SeriesColours = "position" | "series";
export interface Prefixes {
  /** The chart namespace's prefix with its colon, "c:". */
  readonly p: string;
  /** DrawingML's, "a:"; `bound` false when the part's root does not bind it. */
  readonly a: string;
  readonly bound: boolean;
}

const FILLS = new Set(["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"]);
const GEOMETRY = new Set(["xfrm", "custGeom", "prstGeom"]);
const slice = (t: XmlTokens, el: number): string => {
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};
/** The series that Word's chart filter hides: in an extension of their plot, each with a c:idx and a c:order of its own. */
export const hiddenSeries = (t: XmlTokens): number[] => descendants(t, t.root, "ser", C15);
export const idxOf = (t: XmlTokens, ser: number, at: number): number => {
  const k = kid(t, ser, "idx", CHART);
  return k === undefined ? at : (int(attr(t, k, "val")) ?? at);
};

/** `inner` as the first child of `el` not in `skip`: inserted, or an empty tag written again with it. */
function putInside(t: XmlTokens, el: number, inner: string, skip: ReadonlySet<string>): XmlSplice {
  if (t.pair[el] === el) {
    const text = slice(t, el).replace(/\s*\/>$/u, "");
    return { ...elementRange(t, el), text: `${text}>${inner}</${tagName(t, el)}>` };
  }
  const next = childElements(t, el).find((k) => !skip.has(localName(tagName(t, k))));
  const at = next === undefined ? (t.start[t.pair[el] ?? el] ?? 0) : elementRange(t, next).from;
  return { from: at, to: at, text: inner };
}

/** The splices that give series `ser` the colour `xml`: inside its c:spPr, or a whole c:spPr where it has none. */
function coloured(
  t: XmlTokens,
  ser: number,
  xml: string,
  x: Prefixes,
): { readonly whole: string } | { readonly splices: XmlSplice[] } {
  const line = drawsLine(t, ser);
  const fill = `<${x.a}solidFill>${xml}</${x.a}solidFill>`;
  const ln = `<${x.a}ln w="28575" cap="rnd">${fill}<${x.a}round/></${x.a}ln>`;
  const sp = kid(t, ser, "spPr", CHART);
  if (sp === undefined || t.pair[sp] === sp) {
    const ns = x.bound ? "" : ` xmlns:${x.a.slice(0, -1)}="${A}"`;
    return { whole: `<${x.p}spPr${ns}>${line ? ln : fill}</${x.p}spPr>` };
  }
  const holder = line ? kid(t, sp, "ln", A) : sp;
  if (holder === undefined)
    return { splices: [putInside(t, sp, ln, new Set([...GEOMETRY, ...FILLS]))] };
  const had = childElements(t, holder).find((k) => FILLS.has(localName(tagName(t, k))));
  if (had !== undefined) return { splices: [{ ...elementRange(t, had), text: fill }] };
  return { splices: [putInside(t, holder, fill, line ? new Set<string>() : GEOMETRY)] };
}

/** Where a series' c:spPr goes when it has none: after its name, its order or its index. */
function spPrAt(t: XmlTokens, ser: number): number {
  const after = ["tx", "order", "idx"]
    .map((k) => kid(t, ser, k, CHART))
    .find((k) => k !== undefined);
  return after === undefined ? (t.start[ser + 1] ?? 0) : elementRange(t, after).to;
}

/** The splices that make `xml` a kept series' own colour: what it drew with, or a colour a chart_look op names. */
export function keptColour(
  t: XmlTokens,
  ser: number,
  xml: string,
  x: Prefixes,
): XmlSplice[] {
  const r = coloured(t, ser, xml, x);
  if ("splices" in r) return r.splices;
  const sp = kid(t, ser, "spPr", CHART);
  if (sp !== undefined) return [{ ...elementRange(t, sp), text: r.whole }];
  const at = spPrAt(t, ser);
  return [{ from: at, to: at, text: r.whole }];
}

/** A new series' c:spPr: its template's, in the new series' colour; "" for none. */
export function newLook(t: XmlTokens, n: NewLook, x: Prefixes): string {
  const sp = kid(t, n.tpl, "spPr", CHART);
  const text = sp === undefined ? "" : slice(t, sp);
  const xml = n.colour?.xml ?? null;
  if (xml === null || ownColour(t, n.tpl)?.xml === xml) return text;
  if (scatters(t, n.tpl)) return recoloured(t, n)(text);
  const r = coloured(t, n.tpl, xml, x);
  if ("whole" in r || sp === undefined) return "whole" in r ? r.whole : text;
  const from = elementRange(t, sp).from;
  return spliceXml(
    text,
    r.splices.map((s) => ({ ...s, from: s.from - from, to: s.to - from })),
  );
}

/** Text copied from a new series' template, its colour moved to the new one's: a line's marker. */
export function recoloured(t: XmlTokens, n: NewLook): (text: string) => string {
  const was = ownColour(t, n.tpl)?.xml ?? null;
  const now = n.colour?.xml ?? null;
  return (text) => (was === null || now === null ? text : text.split(was).join(now));
}

/** A plot that draws one colour per point: a pie, or varyColors with one series. */
export function perPoint(t: XmlTokens, plot: number, series: number): boolean {
  const local = localName(tagName(t, plot));
  if (local === "pieChart" || local === "pie3DChart" || local === "doughnutChart") return true;
  const v = kid(t, plot, "varyColors", CHART);
  return series <= 1 && v !== undefined && bool(attr(t, v, "val"), true);
}

/**
 * The first free c:idx whose palette colour a person tells from every colour in use, `used` by RRGGBB (shades.ts); with
 * no ground to see them on, the first free one.
 */
function nextLook(
  palette: Palette,
  idxs: ReadonlySet<number>,
  used: readonly string[],
  g: Ground | null,
): Omit<NewLook, "tpl"> {
  const free = (k: number): boolean => !idxs.has(k);
  const colours = Array.from({ length: SHADES }, (_, k) => palette?.(k) ?? null);
  const hexes = colours.map((c) => (c?.xml == null || g === null ? null : hexOf(c.xml, g)));
  const k = g === null ? -1 : pickColour(hexes, free, used, g.under);
  if (k >= 0) return { idx: k, colour: colours[k] ?? null };
  let first = 0;
  while (!free(first)) first++;
  return { idx: first, colour: palette?.(first) ?? null };
}

/** The c:idx, each its colour's place among the shades, of `n` series added to a chart that holds `sers`. */
export function freshPlaces(
  t: XmlTokens,
  sers: readonly number[],
  n: number,
  as: { readonly palette: Palette; readonly ground: Ground },
): number[] {
  const had = sers.map((el, i) => ({ el, idx: idxOf(t, el, i) }));
  const idxs = new Set(had.map((s) => s.idx));
  const used = seen(seriesColours(t, had, as.palette), as.ground);
  return Array.from({ length: n }, () => {
    const { idx, colour } = nextLook(shades("a:"), idxs, used, as.ground);
    idxs.add(idx);
    used.push(...seen([colour ?? undefined], as.ground));
    return idx;
  });
}

/** The chart's series before the op: their c:idx, their colours as drawn, and the palette a new one picks from. */
interface Before {
  readonly idxs: readonly number[];
  /** The c:idx of series that a filter hides, which no other may have. */
  readonly hidden: readonly number[];
  readonly colours: readonly Colour[];
  readonly choose: Palette;
  readonly last: number;
  readonly ground: Ground | null;
}

/** The colours drawn, as RRGGBB, those the ground does not know left out. */
const seen = (colours: readonly (Colour | undefined)[], g: Ground | null): string[] =>
  colours.flatMap((c) => (c?.xml == null || g === null ? [] : (hexOf(c.xml, g) ?? [])));

/** What a plan gives: each new series' look, and the colour and c:idx (null: its own) each kept series is to take. */
interface Plan {
  readonly fresh: NewLook[];
  readonly kept: {
    readonly i: number;
    readonly colour: Colour | undefined;
    readonly idx: number | null;
  }[];
}

/** The colour plan: kept series keep their colours, a new one takes a removed one's, then the next free colour. */
function bySeries(read: ChartRead, from: readonly (number | null)[], b: Before): Plan {
  const keep = new Set(from.flatMap((f) => (f === null ? [] : [f])));
  const gone = read.series.map((_, i) => i).filter((i) => !keep.has(i));
  const usedIdx = new Set([...b.hidden, ...[...keep].map((i) => b.idxs[i] ?? i)]);
  const used = seen([...keep].map((i) => b.colours[i]), b.ground);
  const fresh = from.flatMap((f, p): NewLook[] => {
    if (f !== null) return [];
    const beside = read.series[from.slice(0, p).findLast((x) => x !== null) ?? -1]?.el ?? b.last;
    const g = gone.shift();
    const el = g === undefined ? undefined : read.series[g]?.el;
    const n =
      g === undefined || el === undefined
        ? { ...nextLook(b.choose, usedIdx, used, b.ground), tpl: beside }
        : { idx: b.idxs[g] ?? g, colour: b.colours[g] ?? null, tpl: el };
    usedIdx.add(n.idx);
    used.push(...seen([n.colour ?? undefined], b.ground));
    return [n];
  });
  const kept = [...keep].map((i) => ({ i, colour: b.colours[i], idx: null }));
  return { fresh, kept };
}

/**
 * The positional plan: the series at place p takes the colour and c:idx place p had, so what draws by c:idx (a
 * marker) follows too; a new one there copies the look of the series that held it.
 */
function byPosition(read: ChartRead, from: readonly (number | null)[], b: Before): Plan {
  const usedIdx = new Set([...b.hidden, ...from.flatMap((_, p) => b.idxs.slice(p, p + 1))]);
  const used = seen(from.map((_, p) => b.colours[p]), b.ground);
  const fresh: NewLook[] = [];
  const kept: Plan["kept"][number][] = [];
  from.forEach((f, p) => {
    const colour = b.colours[p];
    const idx = b.idxs[p];
    if (f !== null && (colour !== undefined || idx !== undefined)) {
      kept.push({ i: f, colour: colour ?? b.colours[f], idx: idx ?? null });
      return;
    }
    if (f !== null) {
      // Past the last place there was, the next colour, as a new series there takes.
      const n = nextLook(b.choose, usedIdx, used, b.ground);
      usedIdx.add(n.idx);
      used.push(...seen([n.colour ?? undefined], b.ground));
      kept.push({ i: f, colour: n.colour ?? b.colours[f], idx: n.idx });
      return;
    }
    const tpl = read.series[p]?.el;
    const n =
      colour === undefined || tpl === undefined || idx === undefined
        ? { ...nextLook(b.choose, usedIdx, used, b.ground), tpl: b.last }
        : { idx, colour, tpl };
    usedIdx.add(n.idx);
    used.push(...seen([n.colour ?? undefined], b.ground));
    fresh.push(n);
  });
  return { fresh, kept };
}

/** A kept series' c:idx written again, and a line's marker moved from its old own colour to its new one. */
function keptMarks(
  t: XmlTokens,
  el: number,
  idx: number | null,
  was: Colour,
  now: string | null,
  x: Prefixes,
): XmlSplice[] {
  const out: XmlSplice[] = [];
  const k = kid(t, el, "idx", CHART);
  if (idx !== null && k !== undefined && idxOf(t, el, idx) !== idx)
    out.push({ ...elementRange(t, k), text: `<${x.p}idx val="${idx}"/>` });
  const marker = drawsLine(t, el) ? kid(t, el, "marker", CHART) : undefined;
  const text = marker === undefined ? "" : slice(t, marker);
  if (marker !== undefined && now !== null && was.own && was.xml !== null && text.includes(was.xml))
    out.push({ ...elementRange(t, marker), text: text.split(was.xml).join(now) });
  return out;
}

/** A palette whose colours go by value, as the Office theme has them: in a file with no theme a viewer finds none by name. */
const byValue = (palette: NonNullable<Palette>, a: string): NonNullable<Palette> => (idx) => {
  const c = palette(idx);
  const hex = c.xml === null ? null : hexOf(c.xml, OFFICE_GROUND);
  return hex === null ? c : { ...c, xml: `<${a}srgbClr val="${hex}"/>` };
};

/** The shades a new series or point chooses from, by value where the file has no theme. */
const shadesOn = (ground: Ground | null, a: string): NonNullable<Palette> => (ground === OFFICE_GROUND ? byValue(shades(a), a) : shades(a));

/**
 * The looks of a series' new points where each of the others has a colour of its own, as the slices of a pie do: the last
 * one's, in the first colour that none has.
 */
export function newPointLooks(t: XmlTokens, looks: readonly number[], from: PointsFrom, a: string, ground: Ground | null): AtPlace[] {
  const own = new Map(
    looks.flatMap((el) => {
      const [sp, place] = [kid(t, el, "spPr", CHART), placeOf(t, el)];
      const fill = sp === undefined ? undefined : kid(t, sp, "solidFill", A);
      const colour = fill === undefined ? undefined : childElements(t, fill)[0];
      return place === null || colour === undefined ? [] : [[place, { el, colour }] as const];
    }),
  );
  const had = from.flatMap((i) => (i === null ? [] : [own.get(i)]));
  const like = had.at(-1);
  if (ground === null || like === undefined || had.includes(undefined)) return [];
  const used = had.flatMap((x) => (x === undefined ? [] : (hexOf(slice(t, x.colour), ground) ?? [])));
  // What sets the one slice it is like apart from the rest is not the new one's.
  const cut = ["explosion", "extLst"].flatMap((k) => kid(t, like.el, k, CHART) ?? []).map((k) => ({ ...elementRange(t, k), text: "" }));
  return from.flatMap((i, place) => {
    if (i !== null) return [];
    const { colour } = nextLook(shadesOn(ground, a), new Set(), used, ground);
    used.push(...seen([colour ?? undefined], ground));
    return [atPlace(t, like.el, place, [...cut, { ...elementRange(t, like.colour), text: colour?.xml ?? slice(t, like.colour) }])];
  });
}

/**
 * Each new series' c:idx, colour and template, and each kept series given the colour it now draws in as its own
 * fill; null: no series came or went.
 */
export function colourPlan(
  t: XmlTokens,
  read: ChartRead,
  from: readonly (number | null)[],
  named: Palette,
  x: Prefixes & { readonly by: SeriesColours },
  ground: Ground | null,
): ColourPlan | null {
  const themed = ground !== OFFICE_GROUND;
  const palette = themed || named === null ? named : byValue(named, x.a);
  const plot = read.plots[0];
  const keep = new Set(from.flatMap((f) => (f === null ? [] : [f])));
  const gone = read.series.filter((_, i) => !keep.has(i)).length;
  const added = from.filter((f) => f === null).length;
  if (plot === undefined || (gone === 0 && added === 0)) return null;
  const idxs = read.series.map((s, i) => idxOf(t, s.el, i));
  const colours = seriesColours(
    t,
    read.series.map((s, i) => ({ el: s.el, idx: idxs[i] ?? i })),
    palette,
  );
  const last =
    read.series[[...keep].at(-1) ?? read.series.length - 1]?.el ?? read.series[0]?.el ?? 0;
  // Series that each carry their own colour take the next accent even where the chart's own palette is unknown.
  const known = palette !== null || colours.some((c) => c.own && c.xml !== null);
  const choose = named?.cycles === true ? palette : known ? shadesOn(ground, x.a) : null;
  const hidden = hiddenSeries(t).map((el) => idxOf(t, el, -1));
  const b: Before = { idxs, hidden, colours, choose, last, ground };
  const plan = x.by === "series" ? bySeries(read, from, b) : byPosition(read, from, b);
  if (perPoint(t, plot.el, from.length)) return { fresh: plan.fresh, kept: [] };
  const kept = plan.kept.flatMap(({ i, colour, idx }) => {
    const now = colours[i];
    const el = read.series[i]?.el;
    if (now === undefined || el === undefined || scatters(t, el)) return [];
    const want = colour?.xml ?? null;
    const fill =
      want === null || (now.own && now.xml === want) ? [] : keptColour(t, el, want, x);
    return [...fill, ...keptMarks(t, el, idx, now, want, x)];
  });
  return { fresh: plan.fresh, kept };
}
