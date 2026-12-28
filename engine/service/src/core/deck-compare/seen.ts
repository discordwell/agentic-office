// What a reader of the slide sees of a property, whatever states it: the run, its box, the layout or the theme. Two
// decks can spell one look in many ways, as a theme's colour or as its figure, and a program that writes a deck anew
// rounds what it writes, so a figure is compared within what no eye can tell.
import type { ColorValue } from "@agentic-office/contracts";
import { coverOf, drawColor, drawnFill, drawnRun, effectiveBody, effectivePara, faceOf, type Fill, type PieceModel, type SlideModel, type TextAt } from "../pml/index.ts";
import type { ColorMap, ParagraphModel, RunModel, ThemeModel } from "../pml/model.ts";
import { layoutOf, masterOf } from "../pml/match.ts";
import { IDENTITY_MAP } from "../pml/masters.ts";
import { linkTarget } from "../pieces/text.ts";
import type { DeckSide } from "./side.ts";

/** A colour as drawn, and how much of what is behind it it covers. */
export interface Ink {
  readonly rgb: string;
  readonly cover: number;
}
/** A figure with how far another may lie from it and look the same, a colour, or words. */
export type Seen = string | Ink | { readonly n: number; readonly near: number };
export type SeenBy = ReadonlyMap<string, Seen>;

const channel = (hex: string, k: number): number => Number.parseInt(hex.slice(k, k + 2), 16);
/** Colours nearer than this in each channel are one. */
const INK_NEAR = 3;

export function looksSame(a: Seen, b: Seen): boolean {
  if (typeof a === "string" || typeof b === "string") return a === b;
  if ("n" in a) return "n" in b && Math.abs(a.n - b.n) <= Math.max(a.near, b.near);
  if ("n" in b) return false;
  return Math.abs(a.cover - b.cover) < 0.02 && [0, 2, 4].every((k) => Math.abs(channel(a.rgb, k) - channel(b.rgb, k)) <= INK_NEAR);
}

const figure = (n: number, near: number): Seen => ({ n, near });
/** A length in the file's unit: the programs that work in hundredths of a millimetre round to 360 of it. */
const length = (n: number): Seen => figure(n, 800);
/** What stands between a box's edge and its words: a tenth of an inch is written as two and a half millimetres. */
const inset = (n: number): Seen => figure(n, 1600);

export interface Ground {
  readonly theme: ThemeModel;
  readonly map: ColorMap;
}
export function groundOf(s: DeckSide, slide: SlideModel): Ground | null {
  const master = masterOf(s.deck, slide);
  if (master === null) return null;
  return { theme: master.theme, map: slide.clrMapOvr ?? layoutOf(s.deck, slide)?.clrMapOvr ?? master.clrMap ?? IDENTITY_MAP };
}
export const inkOf = (v: ColorValue, g: Ground): Ink => ({ rgb: drawColor(v, { theme: g.theme.colors, map: g.map }).rgb, cover: coverOf(v) });

const EAST_ASIAN = /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/u;
const COMPLEX = /[\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0E7F]/u;

const wordsOf = (r: RunModel | undefined): string => (r?.kind === "text" || r?.kind === "field" ? r.text : "");

/** What run `i` of the paragraph draws. Past the last run, what words typed into it would. */
export function runSeen(s: DeckSide, slide: SlideModel, at: TextAt, p: number, i: number, r: RunModel | undefined): SeenBy {
  const drawn = drawnRun(s.deck, slide, at, p, i);
  if (drawn === null) return new Map();
  const { props, theme, map } = drawn;
  const words = wordsOf(r);
  const face = (f: typeof props.font): string => (f === undefined ? "" : faceOf(f, theme));
  const part = "notes" in at ? (slide.notes?.part ?? slide.part) : slide.part;
  const link = linkTarget(s.doc, part, props.link);
  const out = new Map<string, Seen>([
    ["size", figure(props.size ?? 1800, 15)],
    ["bold", String(props.bold ?? false)],
    ["italic", String(props.italic ?? false)],
    ["underline", props.underline ?? "none"],
    ["strike", props.strike ?? "noStrike"],
    ["caps", props.caps ?? "none"],
    ["spacing", figure(props.spacing ?? 0, 5)],
    ["baseline", figure(props.baseline ?? 0, 4000)],
    ["font", words.trim() === "" ? "" : face(props.font)],
    ["ea", EAST_ASIAN.test(words) ? face(props.ea) : ""],
    ["cs", COMPLEX.test(words) ? face(props.cs) : ""],
    ["sym", ""],
    ["rtl", ""],
    ["link", link ?? ""],
  ]);
  // The colour of a link is the theme's, whatever its words state.
  if (link !== null) out.set("fill", "link");
  else if (props.color !== undefined) out.set("fill", inkOf(props.color, { theme, map }));
  return out;
}

/** The size of a paragraph's largest words, in points, which its spaces in percent are of. */
function sizeOf(s: DeckSide, slide: SlideModel, at: TextAt, p: number, para: ParagraphModel): number {
  const runs = para.runs.length === 0 ? [0] : para.runs.map((_, i) => i);
  return Math.max(...runs.map((i) => drawnRun(s.deck, slide, at, p, i)?.props.size ?? 1800)) / 100;
}

export function paraSeen(s: DeckSide, slide: SlideModel, at: TextAt, p: number, para: ParagraphModel): SeenBy {
  const e = effectivePara(s.deck, slide, at, p);
  const ground = groundOf(s, slide);
  const size = sizeOf(s, slide, at, p, para);
  const points = (x: typeof e.before): Seen => figure("pts" in x ? x.pts : (x.pct / 100) * size, 0.25);
  const { bullet } = e;
  const mark = bullet.kind === "char" ? bullet.char : bullet.kind === "auto" ? `${bullet.scheme} ${bullet.start}` : bullet.kind;
  const plain = bullet.kind === "none";
  return new Map<string, Seen>([
    ["level", String(para.level)],
    ["align", e.align],
    ["rtl", String(e.rtl)],
    ["marL", length(e.marL)],
    ["marR", length(0)],
    ["indent", length(e.indent)],
    ["lineSpacing", "pct" in e.lineSpacing ? figure(e.lineSpacing.pct, 0.6) : `${Math.round(e.lineSpacing.pts * 5) / 5} pt`],
    ["before", points(e.before)],
    ["after", points(e.after)],
    ["bullet", mark],
    ...(plain ? [["bulletFont", ""] as const, ["bulletSize", ""] as const, ["bulletColour", ""] as const] : []),
    ...(!plain && e.markColor !== undefined && ground !== null ? [["bulletColour", inkOf(e.markColor, ground)] as const] : []),
  ]);
}

/** `drawnOnly`: a way to fit the words that has changed nothing yet is none, as a program that fits its own way leaves it out. */
export function bodySeen(s: DeckSide, slide: SlideModel, piece: PieceModel, drawnOnly: boolean): SeenBy {
  const b = effectiveBody(s.deck, slide, piece);
  const fit = b.autofit;
  const scale = fit?.kind === "shrink" ? `${fit.fontScale ?? 100}/${fit.lnSpcReduction ?? 0}` : "100/0";
  return new Map<string, Seen>([
    ["insetLeft", inset(b.insets.l ?? 0)],
    ["insetTop", inset(b.insets.t ?? 0)],
    ["insetRight", inset(b.insets.r ?? 0)],
    ["insetBottom", inset(b.insets.b ?? 0)],
    ["anchor", b.anchor ?? "t"],
    ["vert", b.vert ?? "horz"],
    ["wrap", b.wrap ?? "square"],
    ["columns", String(b.columns ?? 1)],
    ["columnGap", (b.columns ?? 1) > 1 ? length(b.columnGap ?? 0) : ""],
    ["warp", b.warp ?? ""],
    ["autofit", drawnOnly ? scale : `${fit?.kind ?? "none"} ${scale}`],
  ]);
}

/** A fill as drawn; null for one of several colours or a picture, which its own spelling says. */
function fillSeen(f: Fill | null, g: Ground): Seen | null {
  if (f === null || f === "gradient" || f === "picture" || f === "pattern") return null;
  return f === "none" || f === "inherited" ? "none" : inkOf(f, g);
}

export function cellSeen(s: DeckSide, slide: SlideModel, piece: PieceModel, r: number, c: number): SeenBy {
  const g = groundOf(s, slide);
  const cell = piece.table?.rows[r]?.cells[c];
  if (g === null || piece.table === null || cell === undefined) return new Map();
  const fill = fillSeen(drawnFill(s.deck, piece.table, r, c), g);
  return new Map<string, Seen>([
    ...(fill === null ? [] : [["fill", fill] as const]),
    ["insetLeft", inset(cell.insets.l ?? 91_440)],
    ["insetRight", inset(cell.insets.r ?? 91_440)],
    ["insetTop", inset(cell.insets.t ?? 45_720)],
    ["insetBottom", inset(cell.insets.b ?? 45_720)],
    ["anchor", cell.anchor ?? "t"],
    ["vert", cell.vert ?? "horz"],
  ]);
}

/** What a box draws of its fill: its own, its placeholder's, or its style's plain one. */
export function shapeSeen(s: DeckSide, slide: SlideModel, piece: PieceModel): SeenBy {
  const g = groundOf(s, slide);
  if (g === null) return new Map();
  const given = piece.placeholder === null ? null : placeholderFill(s, slide, piece);
  const own = piece.fill !== "inherited" ? piece.fill : (given ?? null);
  // A style names one of the theme's fills, of which the first alone is always the plain colour.
  const fill = own !== null ? fillSeen(own, g) : piece.style?.fill == null ? "none" : null;
  return new Map<string, Seen>([
    ...(fill === null ? [] : [["fill", fill] as const]),
    ...(piece.outline ? [] : [["line", "none"] as const]),
  ]);
}
function placeholderFill(s: DeckSide, slide: SlideModel, piece: PieceModel): Fill | null {
  const ph = piece.placeholder;
  const layout = layoutOf(s.deck, slide);
  const at = layout?.placeholders.find((p) => p.idx === ph?.idx) ?? layout?.placeholders.find((p) => p.type === ph?.type);
  return at === undefined || at.fill === "inherited" ? null : at.fill;
}
