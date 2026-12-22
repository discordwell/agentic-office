// A paragraph's own a:pPr with its bullet taken off or given back. Taken off: a:buNone, its first line where the
// bullet stood and its other lines under it (marL at the level's marL plus its indent, indent 0), as PowerPoint's
// layouts write a body level that draws no bullet: marL="0" indent="0" at the first level. Given back: those two
// dropped where they hold the first line so, and the level's hanging indent places the bullet again. A bullet of its own
// on a line whose level has no such indent, a card's or a text box's, takes the indents of a bullet beside it, or a hang
// as wide for its size as the deck's body lists have, so its words do not stand against the bullet. A new line that draws
// a bullet is numbered in its place, in the same hanging indent where that has room for a number (numbering.ts).
import { effectivePara, levelPara, levelSize, masterOf, type DeckModel, type EffectivePara, type SlideModel } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import { attrOf, BULLETS, newEl, PPR_ATTRS, PPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import { numbered, numberingOf, type Numbering } from "./numbering.ts";
import type { Para } from "./para.ts";
import type { BodyLoc } from "./units.ts";

const EMU_PER_PT = 12700;

/** A left margin and first-line indent, in EMU. */
interface Indents {
  readonly marL: number;
  readonly indent: number;
}

const flushAt = (at: Indents): string => String(Math.max(0, at.marL + at.indent));

/** The indents a paragraph draws with: its a:pPr's own, else its level's. */
function drawn(pPr: El | null, level: Indents): Indents {
  const own = (name: "marL" | "indent"): number => {
    const v = pPr === null ? undefined : attrOf(pPr, name);
    return v === undefined || !Number.isFinite(Number(v)) ? level[name] : Number(v);
  };
  return { marL: own("marL"), indent: own("indent") };
}

function bulletOff(pPr: El, at: Indents, pfx: string): El {
  const placed = withAttr(withAttr(pPr, "marL", flushAt(at), PPR_ATTRS), "indent", "0", PPR_ATTRS);
  return withKid(placed, BULLETS, A, { local: "buNone", xml: `<${pfx}buNone/>` }, PPR_KIDS);
}

function bulletBack(pPr: El, level: Indents): El {
  const flush = attrOf(pPr, "indent") === "0" && attrOf(pPr, "marL") === flushAt(level);
  // A number's own indents go with it where the number stood where the level's bullet does.
  const its = pPr.kids.some((k) => k.ns === A && k.local === "buAutoNum") && flushAt(drawn(pPr, level)) === flushAt(level);
  if (!(flush || its) || level.indent === 0) return pPr;
  return withAttr(withAttr(pPr, "marL", null, PPR_ATTRS), "indent", null, PPR_ATTRS);
}

/** Whether a paragraph draws a bullet: its a:pPr's own, else its level's. */
function draws(pPr: El, level: EffectivePara): boolean {
  const own = pPr.kids.find((k) => k.ns === A && BULLETS.includes(k.local));
  return own === undefined ? level.bullet.kind !== "none" : own.local !== "buNone";
}

/** How far a body list's words stand from its bullet, for each point of their size, where the deck's master has none. */
const HANG = 228600 / 28;

/** The hanging indent of a bullet beside words of `pt` points, in the proportion the deck's body lists have it. */
function hangFor(deck: DeckModel, slide: SlideModel, pt: number): number {
  const list = masterOf(deck, slide)?.txStyles.body?.get(1);
  const [indent, size] = [list?.indent ?? 0, (list?.defRun?.size ?? 0) / 100];
  return Math.round(pt * (indent < 0 && size > 0 ? -indent / size : HANG));
}

/** Where a level's lines start: one the deck sets no further in than the first starts a hang further in for each level. */
function stepped(lv: Indents, first: Indents | undefined, level: number, hang: number): Indents {
  const same = first !== undefined && lv.marL + lv.indent <= first.marL + first.indent;
  return level > 1 && same ? { marL: lv.marL + (level - 1) * hang, indent: lv.indent } : lv;
}

/**
 * The a:pPr with its words hung off its bullet: as those `beside` it hang, else by `hang` from where its first line
 * stood; itself where they hang already.
 */
function hung(pPr: El, level: Indents, beside: Indents | null, hang: number): El {
  const at = drawn(pPr, level);
  if (at.indent < 0) return pPr;
  const to = beside ?? { marL: at.marL + at.indent + hang, indent: -hang };
  return withAttr(withAttr(pPr, "marL", String(to.marL), PPR_ATTRS), "indent", String(to.indent), PPR_ATTRS);
}

/** The indents of a bullet the body draws at `level` with its words hung off it, the first such; null for none. */
function besideAt(deck: DeckModel, loc: BodyLoc, level: number): Indents | null {
  const all = loc.body.paragraphs.map((p, k) => (p.level === level ? effectivePara(deck, loc.slide, loc.at, k) : null));
  return all.find((x) => x !== null && x.bullet.kind !== "none" && x.indent < 0) ?? null;
}

/**
 * The a:pPr of paragraph `para` at `level` of the body at `loc` as its bullet `to` leaves its indents: taken off
 * ("none") where it draws one, given one of its own, or its level's given back (null); its own a:pPr where it stays.
 */
export function bulletIndents(deck: DeckModel, loc: BodyLoc, level: number, para: Para, to: string | null): El | null {
  const { pPr, pfx } = para;
  const lv = levelPara(deck, loc.slide, loc.at, level);
  const was = pPr ?? newEl(`${pfx}pPr`);
  if (lv === null || (to === "none" && !draws(was, lv))) return pPr;
  const back = to === "none" ? bulletOff(was, drawn(pPr, lv), pfx) : bulletBack(was, lv);
  const hang = hangFor(deck, loc.slide, sizeOf(deck, loc, level, para));
  const from = stepped(lv, levelPara(deck, loc.slide, loc.at, 1) ?? undefined, level, hang);
  const now = to === "none" || to === null ? back : hung(back, from, besideAt(deck, loc, level), hang);
  if (now === was) return pPr;
  return now.attrs.length === 0 && now.kids.length === 0 ? null : now;
}

const signed = (pPr: El, char: string, pfx: string): El =>
  withKid(pPr, BULLETS, A, { local: "buChar", xml: `<${pfx}buChar char="${char}"/>` }, PPR_KIDS);

/**
 * The a:pPr of a new paragraph written with the bullet `char`: as it is where it draws one, its level's own where the
 * look it copies took that off, else that bullet and its indents.
 */
export function bulletOn(deck: DeckModel, loc: BodyLoc, level: number, para: Para, char: string): El | null {
  const lv = levelPara(deck, loc.slide, loc.at, level);
  const was = para.pPr ?? newEl(`${para.pfx}pPr`);
  if (lv === null || draws(was, lv)) return para.pPr;
  const own = lv.bullet.kind !== "none";
  const pPr = own ? withKid(was, BULLETS, A, null, PPR_KIDS) : signed(was, char, para.pfx);
  return bulletIndents(deck, loc, level, { ...para, pPr }, own ? null : char);
}

/** The same of a paragraph of a text box about to be made on the slide, whose words are set to `pt` points where named. */
export function bulletOnNew(deck: DeckModel, slide: SlideModel, level: number, para: Para, char: string, pt: number | null): El | null {
  const lv = deck.defaultTextStyle?.get(level);
  const was = para.pPr ?? newEl(`${para.pfx}pPr`);
  if (was.kids.some((k) => k.ns === A && BULLETS.includes(k.local) && k.local !== "buNone")) return para.pPr;
  const size = pt ?? ownSize(para) ?? (lv?.defRun?.size ?? 1800) / 100;
  const hang = hangFor(deck, slide, size);
  const [own, first] = [lv, deck.defaultTextStyle?.get(1)].map((x) => ({ marL: x?.marL ?? 0, indent: x?.indent ?? 0 }));
  return hung(signed(was, char, para.pfx), stepped(own ?? { marL: 0, indent: 0 }, first, level, hang), null, hang);
}

/** The points a paragraph's first run states for itself; null where it states none. */
function ownSize(para: Para): number | null {
  const run = para.items.find((x) => x.kind === "run");
  const own = Number((run?.kind === "run" && run.rPr !== null ? attrOf(run.rPr, "sz") : undefined) ?? Number.NaN);
  return Number.isFinite(own) ? own / 100 : null;
}

/** The points a paragraph's words are: its first run's own size, else its level's. */
const sizeOf = (deck: DeckModel, loc: BodyLoc, level: number, para: Para): number =>
  ownSize(para) ?? levelSize(deck, loc.slide, loc.at, level) ?? 18;

/**
 * The a:pPr of a paragraph at `level` numbered so: the number where its bullet stands, its words where the level's
 * hanging indent has them, or, in an indent too narrow for a number, half again their size further, as PowerPoint
 * sets a numbered list (0.38 in at 18 pt, 0.50 in at 24 pt).
 */
export function numberedIndents(deck: DeckModel, loc: BodyLoc, level: number, para: Para, list: Numbering): El {
  const was = para.pPr ?? newEl(`${para.pfx}pPr`);
  const lv = levelPara(deck, loc.slide, loc.at, level);
  const on = numbered(was, list, para.pfx);
  if (lv === null) return on;
  const at = drawn(was, lv);
  const room = Math.round(1.5 * sizeOf(deck, loc, level, para) * EMU_PER_PT);
  if (-at.indent >= room) return on;
  const marL = String(at.marL + at.indent + room);
  return withAttr(withAttr(on, "marL", marL, PPR_ATTRS), "indent", String(-room), PPR_ATTRS);
}

/**
 * The a:pPr of a new paragraph at `level` numbered from `first` ("1.", "a)") where it draws a bullet, as it is where it
 * is numbered so already; null where it draws none.
 */
export function numberedFrom(
  deck: DeckModel,
  loc: BodyLoc,
  level: number,
  para: Para,
  first: string,
): { readonly pPr: El | null } | null {
  const lv = levelPara(deck, loc.slide, loc.at, level);
  const own = para.pPr?.kids.find((k) => k.ns === A && BULLETS.includes(k.local));
  const list = numberingOf(first);
  if (lv === null || list === null || !draws(para.pPr ?? newEl(`${para.pfx}pPr`), lv)) return null;
  const chain = lv.bullet.kind === "auto" && lv.bullet.scheme === list.scheme && lv.bullet.start === list.startAt;
  return { pPr: chain && own === undefined ? para.pPr : numberedIndents(deck, loc, level, para, list) };
}
