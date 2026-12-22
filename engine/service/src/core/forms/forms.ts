// A deck's forms: its slides that share one arrangement are one form, named by what it is for, and the slide of them
// that shows it best stands for it. A form whose slide draws only what its layout gives is that layout. The forms are few:
// the title slide, a divider and an ending first, then those most slides use.
import type { DeckModel, LayoutModel } from "../pml/index.ts";
import { declaredRun, effectiveRun, layoutOf } from "../pml/index.ts";
import { IN, isFilled, near, right, sameBox, type Seen } from "./seen.ts";
import type { Read } from "./read.ts";

export interface Form {
  readonly name: string;
  /** The slide that stands for it. */
  readonly read: Read;
  /** Every slide that has it, by its place from 0. */
  readonly slides: readonly number[];
  /** The layout that gives it as it is; null where its look stands on the slides. */
  readonly own: LayoutModel | null;
}

/** The most forms a deck gives: as many as a person reads in one list. */
export const FORMS = 12;

const placesOf = (r: Read): readonly (readonly [string, Seen])[] => [
  ...(r.title === null ? [] : [["title", r.title] as const]),
  ...(r.subtitle === null ? [] : [["subtitle", r.subtitle] as const]),
  ...r.texts.map((s) => ["text", s] as const),
  ...r.tables.map((s) => ["table", s] as const),
  ...r.charts.map((s) => ["chart", s] as const),
  ...r.pictures.map((s) => ["picture", s] as const),
];

const drawn = (r: Read): string => [...new Set(r.kept.map((k) => k.draws))].sort().join("\n");

/** Whether two slides are one form: the same places, but for their heights, the same units and the same drawing. */
function alike(a: Read, b: Read): boolean {
  const [pa, pb] = [placesOf(a), placesOf(b)];
  if (pa.length !== pb.length || (a.units === null) !== (b.units === null) || (a.drawing === null) !== (b.drawing === null) || (a.ground === null) !== (b.ground === null)) return false;
  if (a.units !== null && b.units !== null) {
    const [u, v] = [a.units, b.units];
    if (u.way !== v.way || u.units[0]?.length !== v.units[0]?.length || u.units[0]?.[0]?.piece.geometry !== v.units[0]?.[0]?.piece.geometry) return false;
  }
  if (a.slide.layout !== b.slide.layout && drawn(a) !== drawn(b)) return false;
  const free = [...pb];
  return pa.every(([kind, s]) => {
    const k = free.findIndex(([other, o]) => other === kind && near(o.box.x, s.box.x, 0.4) && near(o.box.y, s.box.y, 0.4) && near(right(o.box), right(s.box), 1.2));
    if (k >= 0) free.splice(k, 1);
    return k >= 0;
  });
}

/** Whether the piece shows its layout's look and box: nothing on the slide states another. */
function follows(deck: DeckModel, s: Seen): boolean {
  if (s.piece.placeholder === null) return false;
  if (s.piece.xfrm !== null && s.piece.boxFrom === "slide") {
    const ph = layoutOf(deck, s.slide)?.placeholders.find((p) => p.type === s.piece.placeholder?.type && p.idx === s.piece.placeholder.idx);
    if (ph?.box != null && !sameBox(ph.box, s.box, 0.15)) return false;
  }
  const paragraphs = s.piece.text?.paragraphs ?? [];
  const i = paragraphs.findIndex((p) => p.runs.some((r) => r.kind === "text" && r.text.trim() !== ""));
  if (i < 0) return true;
  const run = paragraphs[i]?.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "") ?? 0;
  const at = { piece: [s.at] };
  const [is, was] = [effectiveRun(deck, s.slide, at, i, run), declaredRun(deck, s.slide, at, i)];
  return is.sizePt === was.sizePt && is.face === was.face && is.caps === was.caps && is.bold === was.bold && is.color.rgb === was.color.rgb;
}

const BACKGROUND = /<(?:\w+:)?bg>/u;

/** Its layout, where the slide draws nothing the layout does not give. */
function ownLayout(deck: DeckModel, r: Read, source: (r: Read) => string): LayoutModel | null {
  const words = [r.title, r.subtitle, ...r.texts].filter((s): s is Seen => s !== null);
  const drawsNothing = r.kept.length === 0 && r.ground === null && r.units === null && r.drawing === null && !BACKGROUND.test(source(r));
  const feet = Object.values(r.foot).every((s) => s.piece.placeholder !== null);
  if (!drawsNothing || !feet || words.length === 0 || !words.every((s) => follows(deck, s))) return null;
  return layoutOf(deck, r.slide) ?? null;
}

const count = (r: Read): number => r.texts.length + r.tables.length + r.charts.length + r.pictures.length + (r.units === null ? 0 : 1) + (r.drawing === null || r.title === null ? 0 : 1);
const bodyless = (r: Read): boolean => r.units === null && r.drawing === null && r.tables.length === 0 && r.charts.length === 0;

/** How the units of a form read: figures where their largest words are a number, steps along a line, or cards. */
function unitsName(r: Read): string {
  const u = r.units;
  if (u === null) return "";
  const first = u.units[0] ?? [];
  const biggest = [...first].filter((s) => s.look !== null).sort((a, b) => (b.look?.sizePt ?? 0) - (a.look?.sizePt ?? 0))[0];
  const isBox = (s: Seen): boolean => s.box.w > IN && s.box.h > IN && (s.piece.outline || isFilled(s));
  const boxed = first.some((s) => s.piece.kind === "group" || isBox(s));
  if (u.way === "column") return "list";
  const counted = u.units.every((x, i) => x.some((s) => s.look !== null && s.look.sizePt === biggest?.look?.sizePt && Number.parseInt(s.look.words, 10) === i + 1));
  if (!counted && biggest?.look !== undefined && biggest?.look !== null && /^\W*[\d.,]+/u.test(biggest.look.words) && biggest.look.sizePt >= 20 && biggest.look.words.length <= 9) return "figures";
  return u.units.length === 2 ? "two panels" : boxed ? "cards" : "steps";
}

function nameOf(r: Read, last: number): string {
  const words = [r.subtitle, ...r.texts].filter((s): s is Seen => s !== null);
  const total = words.reduce((n, s) => n + (s.look?.words.length ?? 0), 0);
  const plain = bodyless(r) && r.pictures.length === 0 && r.foot.sldNum === undefined;
  const bare = words.length === 0 && count(r) === 0;
  if (r.index === 0 && bodyless(r) && words.length <= 4 && !(bare && r.usual)) return "Title slide";
  if (r.index === last && plain && words.length <= 3 && total < 200) return "Closing";
  if (plain && !r.usual && words.length <= 2 && total < 120 && r.title !== null)
    return (r.title.look?.words.length ?? 0) > 60 ? "Statement" : "Divider";
  if (r.title === null && words.length > 0 && bodyless(r)) return "Statement";
  const wide = r.texts.filter((s) => s.box.h > 0.8 * IN || (s.look?.paragraphs ?? 0) > 1);
  const [picture, main] = [r.pictures[0], wide[0]];
  const parts = [
    ...(r.units === null ? [] : [unitsName(r)]),
    ...(r.drawing === null ? [] : ["diagram"]),
    ...(r.tables.length === 0 ? [] : ["table"]),
    ...(r.charts.length === 0 ? [] : [r.charts.length > 1 ? "charts" : "chart"]),
    ...(picture === undefined ? [] : [r.pictures.length > 1 ? "pictures" : main !== undefined && picture.box.x < main.box.x ? "picture left" : main === undefined ? "picture" : "picture right"]),
  ];
  const columns = wide.length > 1 && wide.every((s) => near(s.box.y, wide[0]?.box.y ?? 0, 0.3));
  if (parts.length === 0) return columns ? (wide.length === 2 ? "Title and two columns" : `Title and ${wide.length} columns`) : bare ? "Title only" : "Title and text";
  return `Title, ${parts.join(", ")}${wide.length > 0 ? " and text" : ""}`.replace(/^Title, ([^,]+)$/u, (_, x: string) => (x.endsWith(" and text") ? `Title, ${x}` : `Title and ${x}`));
}

/** The slide that shows a form best: the one with the most units, then the one that has the most of the deck's drawing. */
const best = (rs: readonly Read[]): Read =>
  [...rs].sort((a, b) => (b.units?.units.length ?? 0) - (a.units?.units.length ?? 0) || b.kept.length - a.kept.length || a.index - b.index)[0] as Read;

/** The forms of the slides read; `source` is a slide part's text. */
export function formsOf(deck: DeckModel, reads: readonly Read[], source: (r: Read) => string): Form[] {
  const groups: Read[][] = [];
  for (const r of reads) {
    if (r.slide.hidden || (r.title === null && count(r) === 0)) continue;
    const g = groups.find((x) => x[0] !== undefined && alike(x[0], r));
    if (g === undefined) groups.push([r]);
    else g.push(r);
  }
  const last = reads.length - 1;
  const taken = new Map<string, number>();
  const all = groups.map((g) => ({ g, read: best(g), base: nameOf(g.find((r) => r.index === 0) ?? g[0] as Read, last) }));
  const framed = new Set(["Title slide", "Divider", "Closing"]);
  const kept = [...all]
    .sort((a, b) => Number(framed.has(b.base)) - Number(framed.has(a.base)) || b.g.length - a.g.length || (a.g[0]?.index ?? 0) - (b.g[0]?.index ?? 0))
    .slice(0, FORMS)
    .sort((a, b) => (a.g[0]?.index ?? 0) - (b.g[0]?.index ?? 0));
  return kept.map(({ g, read, base }) => {
    const n = (taken.get(base) ?? 0) + 1;
    taken.set(base, n);
    return { name: n === 1 ? base : `${base} ${n}`, read, slides: g.map((r) => r.index), own: ownLayout(deck, read, source) };
  });
}
