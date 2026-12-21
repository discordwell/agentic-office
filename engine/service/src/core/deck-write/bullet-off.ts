// A paragraph's own a:pPr with its bullet taken off or given back. Taken off: a:buNone, its first line where the
// bullet stood and its other lines under it (marL at the level's marL plus its indent, indent 0), as PowerPoint's
// layouts write a body level that draws no bullet: marL="0" indent="0" at the first level. Given back: those two
// dropped where they hold the first line so, and the level's hanging indent places the bullet again. A new line that
// draws a bullet is numbered in its place, in the same hanging indent where that has room for a number (numbering.ts).
import { levelPara, levelSize, type DeckModel, type EffectivePara } from "../pml/index.ts";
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

/**
 * The a:pPr of a paragraph at `level` of the body at `loc` with its bullet taken off (`off`) where it draws one, or
 * with the indents of one given back, as above; `pPr` itself where it stays as it was.
 */
export function bulletIndents(
  deck: DeckModel,
  loc: BodyLoc,
  level: number,
  pPr: El | null,
  pfx: string,
  off: boolean,
): El | null {
  const lv = levelPara(deck, loc.slide, loc.at, level);
  const was = pPr ?? newEl(`${pfx}pPr`);
  if (lv === null || (off && !draws(was, lv))) return pPr;
  const now = off ? bulletOff(was, drawn(pPr, lv), pfx) : bulletBack(was, lv);
  if (now === was) return pPr;
  return now.attrs.length === 0 && now.kids.length === 0 ? null : now;
}

/** The points a paragraph's words are: its first run's own size, else its level's. */
function sizeOf(deck: DeckModel, loc: BodyLoc, level: number, para: Para): number {
  const run = para.items.find((x) => x.kind === "run");
  const own = Number((run?.kind === "run" && run.rPr !== null ? attrOf(run.rPr, "sz") : undefined) ?? Number.NaN);
  return Number.isFinite(own) ? own / 100 : (levelSize(deck, loc.slide, loc.at, level) ?? 18);
}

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
