// What a line in a free box, a text box, a shape or a table's cell, takes from the worded line beside it: the look that
// line states for itself. What that line leaves to the box, the box's style, list style or table gives both alike, so the
// new one leaves it too: the class's habits are the look of the deck's other boxes, dark words on a card of white ones.
import { A } from "../pml/xml.ts";
import { FILLS, attrOf, BULLETS, newEl, PPR_ATTRS, PPR_KIDS, RPR_ATTRS, RPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import { levelOf, onRuns, type Item, type Para } from "./para.ts";
import type { BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

/** Whether the body is a free box's or a cell's, which no layout gives a look. */
export const isFree = (loc: BodyLoc): boolean => loc.cell !== null || (loc.piece !== null && loc.piece.placeholder === null);

/** Whether a paragraph holds words, so that its look is one a viewer sees. */
export const worded = (p: Para | null): p is Para =>
  p !== null && p.items.some((x) => x.kind === "run" && x.text.trim() !== "");

/** The worded line of a free box at its paragraph `at`; null in a placeholder or notes, or where that line is blank. */
export function lineBeside(w: DeckWork, loc: BodyLoc, at: number): Para | null {
  const para = isFree(loc) ? (w.body(loc).slots.find((s) => s.origin === at)?.para ?? null) : null;
  return worded(para) ? para : null;
}

/** A look that names a picture of its own slide's part, which goes to no line of another. */
const PICTURED = ["blipFill", "buBlip"];

/** `to` with the one of `kids` that `from` holds, where it holds none of them. */
function kidsTaken(to: El, from: El, kids: readonly string[], order: readonly string[]): El {
  const has = (el: El) => el.kids.find((k) => k.ns === A && kids.includes(k.local));
  const kid = has(from);
  return kid === undefined || PICTURED.includes(kid.local) || has(to) !== undefined ? to : withKid(to, kids, A, { local: kid.local, xml: kid.xml }, order);
}

/** `to` with the attributes `names` of `from` that it does not state. */
const attrsTaken = (to: El, from: El, names: readonly string[], order: readonly string[]): El =>
  names.reduce((el, n) => {
    const v = attrOf(from, n);
    return v === undefined || attrOf(el, n) !== undefined ? el : withAttr(el, n, v, order);
  }, to);

const firstRun = (p: Para): El | null => {
  const r = p.items.find((x) => x.kind === "run");
  return r?.kind === "run" ? r.rPr : null;
};

/** A moved line with the size, colour, face, alignment and bullet the line beside it states, where it states none itself. */
export function takeBeside(para: Para, near: Para): Para {
  const by = onRuns(near);
  const run = firstRun(by);
  const items =
    run === null
      ? para.items
      : para.items.map((x): Item => {
          if (x.kind !== "run") return x;
          const own = x.rPr ?? newEl(`${para.pfx}rPr`);
          const sized = attrsTaken(own, run, ["sz"], RPR_ATTRS);
          return { ...x, rPr: kidsTaken(kidsTaken(sized, run, FILLS, RPR_KIDS), run, ["latin"], RPR_KIDS), raw: null };
        });
  if (by.pPr === null) return { ...para, items };
  const own = para.pPr ?? newEl(`${para.pfx}pPr`);
  const listed = own.kids.some((k) => k.ns === A && BULLETS.includes(k.local));
  const names = listed || levelOf(para) !== levelOf(near) ? ["algn"] : ["algn", "marL", "indent"];
  const bulleted = listed ? own : kidsTaken(own, by.pPr, ["buFont"], PPR_KIDS);
  const pPr = kidsTaken(attrsTaken(bulleted, by.pPr, names, PPR_ATTRS), by.pPr, BULLETS, PPR_KIDS);
  return { ...para, items, pPr: pPr.attrs.length === 0 && pPr.kids.length === 0 ? null : pPr };
}
