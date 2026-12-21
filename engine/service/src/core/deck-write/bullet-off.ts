// A paragraph's own a:pPr with its bullet taken off or given back. Taken off: a:buNone, its first line where the
// bullet stood and its other lines under it (marL at the level's marL plus its indent, indent 0), as PowerPoint's
// layouts write a body level that draws no bullet: marL="0" indent="0" at the first level. Given back: those two
// dropped where they hold the first line so, and the level's hanging indent places the bullet again.
import { levelPara, type DeckModel, type EffectivePara } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import { attrOf, BULLETS, newEl, PPR_ATTRS, PPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import type { BodyLoc } from "./units.ts";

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
  if (!flush || level.indent === 0) return pPr;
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
