// One new line of a body as an insert writes it: its words with no bullet typed before them, its look (newpara.ts), and
// its bullet or number.
import type { Mark, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, NewParagraph, OpId } from "@agentic-office/types";
import { markupOf } from "./markup.ts";
import { effectivePara } from "../pml/index.ts";
import { carryRelationships } from "../deck-refs/run-rels.ts";
import { agreedOf } from "./agreed-look.ts";
import { isFree } from "./beside-look.ts";
import type { Slot } from "./body.ts";
import { bulletIndents, bulletOn, numberedFrom } from "./bullet-off.ts";
import { classFor, whereOf } from "./class-look.ts";
import { mostSize } from "./line-size.ts";
import { linkedNew, PartLinks } from "./links.ts";
import { written } from "./marks.ts";
import { newParagraph, type LookSource } from "./newpara.ts";
import { cutStart, withoutNumber, type Words } from "./numbering.ts";
import { levelOf, readPara, writePara, type Para } from "./para.ts";
import { wrongUnit } from "./target.ts";
import { no, ok, unitAt, type BodyLoc, type Resolved } from "./units.ts";
import type { DeckWork } from "./work.ts";

/**
 * A typed bullet, which a body that draws its own would show twice, where the line does not say its bullet beside its
 * words; a typed number, "2. ", is the paragraph's words.
 */
const BULLET_CHAR = /^(?:• |- )/u;

/** Whether paragraphs at `level` of the body draw a bullet: its class says so, or a neighbour at that level does. */
function drawsBullet(w: DeckWork, loc: BodyLoc, level: number): boolean {
  const cls = classFor(w, loc, level);
  if (cls?.look.bullet !== undefined) return cls.look.bullet !== "none";
  const k = loc.body.paragraphs.findIndex((p) => p.level === level);
  return k >= 0 && effectivePara(w.state.deck, loc.slide, loc.at, k).bullet.kind !== "none";
}

function likeOf(w: DeckWork, anchor: AnchorId): Resolved<{ para: Para; part: BodyLoc["part"] }> {
  const r = unitAt(w.bound, anchor);
  if (!r.ok) return r;
  const u = r.value;
  const loc =
    u.kind === "paragraph"
      ? u.body
      : u.kind === "piece" || u.kind === "member" || u.kind === "cell"
        ? u.body
        : null;
  const p = u.kind === "paragraph" ? u.paragraph : 0;
  const model = loc?.body.paragraphs[p];
  if (loc === null || model === undefined)
    return no(wrongUnit(u, "a paragraph to copy the look of", null));
  return ok({ para: readPara(w.plan.tokens(loc.part), model.src.token), part: loc.part });
}

/** The body's paragraphs at `level`. */
const linesAt = (w: DeckWork, loc: BodyLoc, level: number): Para[] =>
  w.body(loc).slots.flatMap((s) => (s.gone !== null || levelOf(s.para) !== level ? [] : [s.para]));

/** The lines on each side of a new line's place, the nearest first; `cell`: its neighbour is another cell's line. */
export interface Sides {
  readonly above: readonly Para[];
  readonly below: readonly Para[];
  readonly cell: boolean;
}

/** A line in the look of another part's has that part's relationships carried over, which a link of its own is not of. */
const linkedLike = (path: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `${path}.like`,
      problem: "a line of another slide, for words that hold a link",
      expected: "a line of this slide, or the words without their link, which a second edit gives them",
      didYouMean: null,
    },
  ],
});

/** One new paragraph's slot, or the refusal its text or level earns. */
export function madeSlot(
  w: DeckWork,
  loc: BodyLoc,
  np: NewParagraph,
  path: string,
  level: number,
  neighbour: Para | null,
  id: OpId,
  index: number,
  given: readonly Mark[] | null,
  sides: Sides,
): Resolved<Slot> {
  if (!Number.isInteger(level) || level < 1 || level > 9)
    return no({ code: "level_out_of_range", anchor: loc.holder, level, max: 9 });
  const markup = markupOf(w.ctx, np.text, index, `${path}.text`, true);
  if (markup !== null) return no(markup);
  const nw = written(w, np.text, `${path}.text`, null);
  if (!nw.ok) return nw;
  let words: Words = { ...nw.value, links: nw.value.links ?? [] };
  const { text } = words;
  const strip = BULLET_CHAR.exec(text);
  if (strip !== null && np.bullet === undefined && drawsBullet(w, loc, level)) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "bullet_char_stripped",
      field: `${path}.text`,
      from: text,
      to: text.slice(strip[0].length),
      anchor: null,
    });
    words = cutStart(words, strip[0].length);
  }
  const free = isFree(loc);
  let src: LookSource = w.ctx.classes && !sides.cell
    ? {
        kind: "class",
        where: whereOf(loc),
        free,
        neighbour,
        agreed: free ? null : agreedOf(linesAt(w, loc, level)),
        most: mostSize(w, loc, level, sides.above, sides.below),
      }
    : { kind: "copy", para: neighbour };
  let likePart: BodyLoc["part"] | null = null;
  if (np.like !== undefined) {
    const like = likeOf(w, np.like);
    if (!like.ok) return like;
    if (words.links.length > 0 && like.value.part !== loc.part) return no(linkedLike(path));
    src = { kind: "like", para: like.value.para };
    likePart = like.value.part;
  }
  const made = (x: Words): Para =>
    linkedNew(
      () => new PartLinks(w, loc.part),
      newParagraph(w, w.body(loc).prefix, x.text, x.marks, level, src, given),
      x.links,
    );
  const para = made(words);
  const { deck } = w.state;
  if (np.bullet === "none") {
    const pPr = bulletIndents(deck, loc, level, para, "none");
    return ok(slotOf(w, loc, { ...para, pPr }, likePart, id));
  }
  if (np.bullet === "•") {
    const pPr = bulletOn(deck, loc, level, para, np.bullet);
    return ok(slotOf(w, loc, { ...para, pPr }, likePart, id));
  }
  const list = np.bullet === undefined ? null : numberedFrom(deck, loc, level, para, np.bullet);
  if (list === null) return ok(slotOf(w, loc, para, likePart, id));
  return ok(slotOf(w, loc, { ...made(withoutNumber(words)), pPr: list.pPr }, likePart, id));
}

function slotOf(
  w: DeckWork,
  loc: BodyLoc,
  para: Para,
  likePart: BodyLoc["part"] | null,
  id: OpId,
): Slot {
  const xml = writePara(para);
  const raw =
    likePart === null
      ? null
      : carryRelationships(
          w.state.doc,
          w.plan,
          xml,
          { part: likePart, t: w.plan.tokens(likePart) },
          { part: loc.part, t: w.plan.tokens(loc.part) },
        );
  return {
    origin: null,
    para,
    raw: raw === xml ? null : raw,
    gone: null,
    by: id,
    made: w.mint(id),
    moved: null,
  };
}
