// set_level: a bullet's level, its sub-bullets moving by the same step unless it goes alone. The level is a:pPr's lvl,
// one less than a person counts; explicit marL, indent and bullet that equal what the old level's class gives are
// dropped, so the paragraph takes its new level's indent and bullet. An own left edge that departed moves by as much as
// the two levels lie apart, as PowerPoint's Tab moves it; an own indent and bullet that departed stay. A title or a
// one-paragraph text box has no levels to set.
import type { RefusalReason } from "@agentic-office/contracts";
import type { BulletsOp, OpId } from "@agentic-office/types";
import { declaredPara, levelPara } from "../pml/index.ts";
import { bulletKey } from "../pieces/looks.ts";
import { A } from "../pml/xml.ts";
import { classOfParagraph } from "./class-look.ts";
import { claimBody } from "./claims.ts";
import { withSubpoints } from "./delete.ts";
import { attrOf, BULLETS, PPR_ATTRS, PPR_KIDS, withAttr, withKid, type El } from "./el.ts";
import { holdsRun, joined, mismatch, stops } from "./expect.ts";
import { levelOf, type Para } from "./para.ts";
import { wrongUnit } from "./target.ts";
import { paragraphAnchor, textAt, unitAt, type BodyLoc, type Unit } from "./units.ts";
import { paraKey, type DeckWork } from "./work.ts";

type SetLevel = Extract<BulletsOp, { op: "set_level" }>;

const TITLES = new Set(["title", "ctrTitle"]);

/** Whether a body is a title's. */
export const isTitle = (loc: BodyLoc): boolean => TITLES.has(loc.piece?.placeholder?.type ?? "");

/** Whether a body takes levels: not a title, and not a text box of one paragraph. */
export function takesLevels(loc: BodyLoc): boolean {
  if (isTitle(loc)) return false;
  return !(
    loc.piece !== null &&
    loc.piece.placeholder === null &&
    loc.body.paragraphs.length === 1
  );
}

const kidXml = (el: El, local: string): string | null =>
  el.kids.find((k) => k.ns === A && k.local === local)?.xml ?? null;

function bulletOf(pPr: El): string | null {
  for (const local of BULLETS) {
    const xml = kidXml(pPr, local);
    if (xml === null) continue;
    if (local === "buNone") return "none";
    if (local === "buChar") return `char:${xml.match(/\schar="([^"]*)"/u)?.[1] ?? ""}`;
    if (local === "buAutoNum")
      return `auto:${xml.match(/\stype="([^"]*)"/u)?.[1] ?? "arabicPeriod"}`;
    return "picture";
  }
  return null;
}

/** A paragraph's own left edge moved by as much as the edges its two levels give lie apart. */
function movedEdge(w: DeckWork, loc: BodyLoc, own: number, was: number, level: number): string {
  const edge = (l: number): number => levelPara(w.state.deck, loc.slide, loc.at, l)?.marL ?? 0;
  return String(Math.max(0, own + edge(level) - edge(was)));
}

/** The paragraph at `level`, with what its old level's class gave it explicitly dropped. */
export function releveled(w: DeckWork, loc: BodyLoc, p: number, para: Para, level: number): Para {
  let pPr = para.pPr ?? { qname: `${para.pfx}pPr`, attrs: [], kids: [] };
  const old = declaredPara(w.state.deck, loc.slide, loc.at, p);
  const cls = classOfParagraph(w, loc, p);
  const own = attrOf(pPr, "marL");
  if (own !== undefined)
    pPr = withAttr(pPr, "marL", own === String(old.marL) ? null : movedEdge(w, loc, Number(own), levelOf(para), level), PPR_ATTRS);
  if (attrOf(pPr, "indent") === String(old.indent)) pPr = withAttr(pPr, "indent", null, PPR_ATTRS);
  const bullet = bulletOf(pPr);
  if (bullet !== null && bullet === (cls?.look.bullet ?? bulletKey(old.bullet)))
    pPr = withKid(pPr, BULLETS, A, null, PPR_KIDS);
  pPr = withAttr(pPr, "lvl", level > 1 ? String(level - 1) : null, PPR_ATTRS);
  const empty = pPr.attrs.length === 0 && pPr.kids.length === 0;
  return { ...para, pPr: empty ? null : pPr };
}

type Target = Extract<Unit, { kind: "paragraph" | "bullet_group" }>;

/** The paragraphs a level change moves: a group's, or a bullet with its sub-points unless it goes alone. */
function movedBy(w: DeckWork, u: Target, alone: boolean, first: number): number[] {
  if (u.kind === "bullet_group")
    return Array.from({ length: u.last - u.first + 1 }, (_, k) => u.first + k);
  return alone ? [first] : withSubpoints(w, u.body, first);
}

/** Each paragraph moved by `delta` levels, within 1 to 9, and declared. */
function relevel(
  w: DeckWork,
  u: Target,
  ps: readonly number[],
  delta: number,
  index: number,
  id: OpId,
): RefusalReason | null {
  const loc = u.body;
  const body = w.body(loc);
  for (const p of ps) {
    const c = w.claim(paraKey(loc, p), index, u.anchor);
    if (c !== null) return c;
    const s = body.at(p);
    const to = Math.min(9, Math.max(1, levelOf(s.para) + delta));
    if (to === levelOf(s.para)) continue;
    body.write(s, releveled(w, loc, p, s.para, to), id);
    w.declare({
      op: id,
      anchor: paragraphAnchor(w.bound, loc, p),
      kind: "paragraph",
      text: textAt(loc, p),
      box: null,
      level: to,
    });
  }
  return null;
}

function planItem(
  w: DeckWork,
  item: SetLevel["items"][number],
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, item.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  if (u.kind !== "paragraph" && u.kind !== "bullet_group")
    return wrongUnit(u, "a bullet or a paragraph", u.kind === "slide" ? "deck.slides" : null);
  if (!takesLevels(u.body)) return wrongUnit(u, "a bullet of a box that holds bullets", null);
  const first = u.kind === "paragraph" ? u.paragraph : u.first;
  const text = textAt(u.body, first);
  if (!holdsRun(text, item.expect)) return mismatch(w.bound, u.anchor, item.expect, text);
  if (!Number.isInteger(item.level) || item.level < 1 || item.level > 9)
    return { code: "level_out_of_range", anchor: u.anchor, level: item.level, max: 9 };
  const clash = claimBody(w, u.body, index, u.anchor);
  if (clash !== null) return clash;
  const delta = item.level - levelOf(w.body(u.body).at(first).para);
  return relevel(w, u, movedBy(w, u, item.alone, first), delta, index, id);
}

export function planLevels(
  w: DeckWork,
  op: SetLevel,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (op.items.length === 0)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].items`,
          problem: "empty",
          expected: "one bullet or more",
          didYouMean: null,
        },
      ],
    };
  const before = w.facts.declared.length;
  let refused: RefusalReason | null = null;
  for (const item of op.items) {
    refused = joined(refused, planItem(w, item, index, id));
    if (stops(refused)) return refused;
  }
  if (refused !== null) return refused;
  return w.facts.declared.length === before
    ? { code: "no_change", index, why: "already_formatted" }
    : null;
}
