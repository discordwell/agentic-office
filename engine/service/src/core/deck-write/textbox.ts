// A new text box: insert_paragraphs with `box` on a slide anchor. It copies `like`'s body properties, list style and
// first paragraph's look, and its size unless `w` and `h` are sent; with no `like` it takes the look of the deck's words
// nearest the size its words will have (near-look.ts), or, where that is not sent, the deck's text class where that is a
// habit, but for one of poster lines too tall for the box, else the presentation's default text style, and needs `w` and `h`. It is refused beside an empty
// placeholder of a text role, unless `like` names a text box, with the call that fills the placeholder. It goes in
// front of every piece, as PowerPoint adds one, named "TextBox N" for id N + 1. A box at the left edge of a title whose
// words have no inset has none at its sides either, so that the words line up.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Emu, InsertParagraphs, OpId, PartName } from "@agentic-office/types";
import { markupOf } from "./markup.ts";
import { bulletOnNew } from "./bullet-off.ts";
import { classFor, habits, stateColor } from "./class-look.ts";
import { newEl } from "./el.ts";
import { faintOn, onDark, textOn } from "./shapes/paint.ts";
import { effectiveBody, type SlideModel } from "../pml/index.ts";
import { kid, A, P } from "../pml/xml.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { elementRange } from "../xml/access.ts";
import { lookNear } from "./near-look.ts";
import { newParagraph, type LookSource } from "./newpara.ts";
import { linkedNew, PartLinks } from "./links.ts";
import { written } from "./marks.ts";
import { emptyPara, paraText, readPara, writePara, type Para } from "./para.ts";
import type { Item } from "./para.ts";
import { wrongUnit } from "./target.ts";
import { nameOf, unitAt, type Unit } from "./units.ts";
import type { DeckWork } from "./work.ts";
import { spokenAs } from "./language-beside.ts";
import { spokenOn } from "./shapes/add.ts";

const TITLES = new Set(["title", "ctrTitle"]);
/** A fiftieth of an inch: two edges this close are one edge. */
const SAME_EDGE = 18_288;
const TEXT_ROLES = new Set(["title", "ctrTitle", "subTitle", "body", "obj"]);

function emptyPlaceholder(
  w: DeckWork,
  slide: Extract<Unit, { kind: "slide" }>,
): RefusalReason | null {
  const empty = slide.slide.pieces
    .map((p, i) => ({ p, i }))
    .filter(
      ({ p }) =>
        p.placeholder !== null &&
        TEXT_ROLES.has(p.placeholder.type) &&
        // A content placeholder that holds a chart, a table or a picture has no text, and is full.
        (p.kind === "text" || p.kind === "shape") &&
        (p.text === null ||
          p.text.paragraphs.every((x) =>
            x.runs.every((r) => r.kind === "text" && r.text.trim() === ""),
          )),
    );
  const pick =
    empty.find(({ p }) => p.placeholder?.type === "body" || p.placeholder?.type === "obj") ??
    empty[0];
  if (pick === undefined) return null;
  const anchor = w.bound.anchorOf(slide.slide.key, "piece", [pick.i]);
  const name = nameOf(w.bound, slide.slide, pick.p);
  if (anchor === null || name === null) return null;
  return { code: "empty_placeholder", slide: slide.anchor, placeholder: anchor, name };
}

interface Like {
  readonly bodyPr: string;
  readonly lstStyle: string;
  readonly first: Para | null;
  readonly w: Emu;
  readonly h: Emu;
  readonly part: PartName;
}

function likeOf(
  w: DeckWork,
  anchor: AnchorId,
): { ok: true; like: Like } | { ok: false; reason: RefusalReason } {
  const r = unitAt(w.bound, anchor);
  if (!r.ok) return r;
  const u = r.value;
  if (
    (u.kind !== "piece" && u.kind !== "member") ||
    u.piece.kind !== "text" ||
    u.piece.placeholder !== null ||
    u.piece.text === null
  )
    return { ok: false, reason: wrongUnit(u, "a text box to copy", null) };
  const t = w.plan.tokens(u.slide.part);
  const tx = u.piece.text.src.token;
  const raw = (i: number | undefined, fallback: string): string => {
    if (i === undefined) return fallback;
    const g = elementRange(t, i);
    return t.source.slice(g.from, g.to);
  };
  const first = u.piece.text.paragraphs[0];
  return {
    ok: true,
    like: {
      bodyPr: raw(kid(t, tx, "bodyPr", A), "<a:bodyPr/>"),
      lstStyle: raw(kid(t, tx, "lstStyle", A), "<a:lstStyle/>"),
      first: first === undefined ? null : readPara(t, first.src.token),
      w: u.piece.box.w,
      h: u.piece.box.h,
      part: u.slide.part,
    },
  };
}

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].box.${field}`, problem, expected, didYouMean: null }],
});

type Slide = Extract<Unit, { kind: "slide" }>;
type Checked = { readonly slide: Slide; readonly like: Like | null } | RefusalReason;

/** The slide and the text box to copy, or the refusal a new text box earns before anything is written. */
function checked(
  w: DeckWork,
  op: InsertParagraphs,
  box: NonNullable<InsertParagraphs["box"]>,
  index: number,
): Checked {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const slide = r.value;
  if (slide.kind !== "slide") return wrongUnit(slide, "a slide, for a new text box", null);
  if (box.like === null) {
    const placeholder = box.beside === true || w.ctx.onlyAsked === true ? null : emptyPlaceholder(w, slide);
    if (placeholder !== null) return placeholder;
    if (box.w === null || box.h === null)
      return invalid(
        index,
        box.w === null ? "w" : "h",
        "missing",
        "w and h in inches, or like naming a text box whose size it copies",
      );
    return { slide, like: null };
  }
  const like = likeOf(w, box.like);
  if (!like.ok) return like.reason;
  const t = w.plan.tokens(slide.slide.part);
  if (
    like.like.part !== slide.slide.part &&
    prefixFor(t, A) !== prefixFor(w.plan.tokens(like.like.part), A)
  )
    return invalid(
      index,
      "like",
      "a text box on a slide whose part names DrawingML differently",
      "a text box on this slide",
    );
  return { slide, like: like.like };
}

/** Each new paragraph in the box's look, or the refusal its level or text earns. */
function paragraphsOf(
  w: DeckWork,
  op: InsertParagraphs,
  index: number,
  slide: Slide,
  a: string,
  src: LookSource,
): Para[] | RefusalReason {
  const paras: Para[] = [];
  const lang = spokenOn(w, slide.slide);
  for (const [j, np] of op.paragraphs.entries()) {
    const path = `ops[${index}].paragraphs[${j}].text`;
    const level = np.level ?? 1;
    if (!Number.isInteger(level) || level < 1 || level > 9)
      return { code: "level_out_of_range", anchor: op.anchor, level, max: 9 };
    const markup = markupOf(w.ctx, np.text, index, path, true);
    if (markup !== null) return markup;
    const nw = written(w, np.text, path, null);
    if (!nw.ok) return nw.reason;
    const para = spokenAs(newParagraph(w, `${a}:`, nw.value.text, nw.value.marks, level, src), lang);
    const { deck } = w.state;
    const hung =
      np.bullet === "•"
        ? { ...para, pPr: bulletOnNew(deck, slide.slide, level, para, np.bullet, op.box?.wordsPt ?? null) }
        : para;
    paras.push(linkedNew(() => new PartLinks(w, slide.slide.part), hung, nw.value.links ?? []));
  }
  return paras;
}

/** The size words have where nothing states one. */
const PLAIN_PT = 18;
const LINE = 1.2 * 12_700;

/** Whether the deck's text boxes have the size of poster lines, of which not one goes in a box `h` high. */
const isPoster = (habit: number | undefined, plain: number, h: Emu | null): boolean =>
  habit !== undefined && h !== null && habit > 2 * plain && habit * LINE > h;

function lookOf(
  w: DeckWork,
  slide: Slide,
  like: Like | null,
  a: string,
  { wordsPt, h }: NonNullable<InsertParagraphs["box"]>,
): LookSource {
  if (like !== null)
    return {
      kind: "like",
      para: like.first ?? emptyPara(`${a}:`, null, null),
    };
  if (!w.ctx.classes) return { kind: "copy", para: null };
  if (wordsPt !== null) return { kind: "near", near: lookNear(w, slide.slide, wordsPt) };
  const where = {
    slide: slide.slide,
    index: slide.index,
    at: { piece: [slide.slide.pieces.length] },
    role: "text" as const,
  };
  const plain = (w.state.deck.defaultTextStyle?.get(1)?.defRun?.size ?? PLAIN_PT * 100) / 100;
  if (isPoster(habits(classFor(w, where, 1)).sizePt, plain, h)) return { kind: "near", near: lookNear(w, slide.slide, plain) };
  return { kind: "class", where, free: false, neighbour: null, agreed: null, most: null };
}

/** The size from which words read at the lesser contrast is 18 pt; under it they need the greater. */
const SMALL = 12;

/** What puts a new line's run in the ink of a dark slide where the colour it was given would not read on it. */
function lit(w: DeckWork, slide: SlideModel, pfx: string): (x: Item) => Item {
  const ink = onDark(w, slide) ? textOn(w, slide, "none") : "none";
  return (x) => {
    if (ink === "none" || x.kind !== "run") return x;
    const own = x.rPr?.kids.find((k) => k.ns === A && k.local === "solidFill")?.xml ?? `<${pfx}solidFill><${pfx}schemeClr val="tx1"/></${pfx}solidFill>`;
    return faintOn(w, slide, own, SMALL) ? { ...x, rPr: stateColor(x.rPr ?? newEl(`${pfx}rPr`), { slot: ink.ref as "tx1", mods: [] }, pfx), raw: null } : x;
  };
}

interface Shape {
  readonly id: number;
  readonly p: string;
  readonly a: string;
  readonly box: { readonly x: Emu; readonly y: Emu; readonly w: Emu; readonly h: Emu };
  /** Its words start at its very edge. */
  readonly flush: boolean;
  /** It keeps its height whatever its words need. */
  readonly kept: boolean;
}

/** Whether a box at `x` starts where the slide's title does, whose words stand on its very edge: its own do too. */
function flushWithTitle(w: DeckWork, slide: SlideModel, x: Emu): boolean {
  const title = slide.pieces.find((p) => TITLES.has(p.placeholder?.type ?? ""));
  if (title === undefined || Math.abs(x - title.box.x) > SAME_EDGE) return false;
  return effectiveBody(w.state.deck, slide, title).insets.l === 0;
}

function shapeXml(s: Shape, like: Like | null, paras: readonly Para[]): string {
  const { p, a, box } = s;
  const sides = s.flush ? ' lIns="0" rIns="0"' : "";
  const bodyPr =
    like?.bodyPr ?? `<${a}:bodyPr wrap="square"${sides} rtlCol="0">${s.kept ? "" : `<${a}:spAutoFit/>`}</${a}:bodyPr>`;
  const lstStyle = like?.lstStyle ?? `<${a}:lstStyle/>`;
  return (
    `<${p}:sp><${p}:nvSpPr><${p}:cNvPr id="${s.id}" name="TextBox ${s.id - 1}"/><${p}:cNvSpPr txBox="1"/><${p}:nvPr/></${p}:nvSpPr>` +
    `<${p}:spPr><${a}:xfrm><${a}:off x="${box.x}" y="${box.y}"/><${a}:ext cx="${box.w}" cy="${box.h}"/></${a}:xfrm>` +
    `<${a}:prstGeom prst="rect"><${a}:avLst/></${a}:prstGeom><${a}:noFill/></${p}:spPr>` +
    `<${p}:txBody>${bodyPr}${lstStyle}${paras.map(writePara).join("")}</${p}:txBody></${p}:sp>`
  );
}

/** The receipt's made units and the effect's declared ones: the box, and its paragraphs when it holds several. */
function record(
  w: DeckWork,
  id: OpId,
  slide: Slide,
  anchor: AnchorId,
  box: Shape["box"],
  paras: readonly Para[],
  paragraphs: readonly AnchorId[],
): void {
  const n = w.slideNumber(slide.slide);
  w.facts.made.push({ op: id, anchor, kind: "piece", slide: n, label: "text box", from: null });
  const only = paras.length === 1 ? paras[0] : undefined;
  w.declare({
    op: id,
    anchor,
    kind: "piece",
    text: only === undefined ? null : paraText(only),
    box,
  });
  paras.forEach((para, k) => {
    const pa = paragraphs[k];
    if (pa === undefined) return;
    w.facts.made.push({
      op: id,
      anchor: pa,
      kind: "paragraph",
      slide: n,
      label: paraText(para),
      from: null,
    });
    w.declare({ op: id, anchor: pa, kind: "paragraph", text: paraText(para), box: null });
  });
}

export function planTextBox(
  w: DeckWork,
  op: InsertParagraphs,
  index: number,
  id: OpId,
): RefusalReason | null {
  const box = op.box;
  if (box === undefined) return null;
  const c = checked(w, op, box, index);
  if ("code" in c) return c;
  const t = w.plan.tokens(c.slide.slide.part);
  const p = prefixFor(t, P);
  const a = prefixFor(t, A);
  if (p === null || a === null)
    return {
      code: "core_fault",
      guard: "post_write_check",
      id: `prefixes of ${c.slide.slide.part}`,
    };
  const asked = paragraphsOf(w, op, index, c.slide, a, lookOf(w, c.slide, c.like, a, box));
  if (!Array.isArray(asked)) return asked;
  // A fill of its own is what its words stand on.
  const paras = c.like === null && box.framed !== "filled" ? asked.map((x) => ({ ...x, items: x.items.map(lit(w, c.slide.slide, `${a}:`)) })) : asked;
  const shape: Shape = {
    id: w.shapeIds.next(c.slide.slide.part, t),
    p,
    a,
    box: {
      x: box.x,
      y: box.y,
      w: box.w ?? c.like?.w ?? (0 as Emu),
      h: box.h ?? c.like?.h ?? (0 as Emu),
    },
    flush: (box.framed === undefined || box.framed === "tall") && flushWithTitle(w, c.slide.slide, box.x),
    kept: box.framed !== undefined,
  };
  const anchor = w.mint(id);
  const paragraphs = paras.length > 1 ? paras.map(() => w.mint(id)) : [];
  w.pieces.push({
    op: id,
    slide: c.slide.slide,
    xml: shapeXml(shape, c.like, paras),
    anchor,
    paragraphs,
    id: shape.id,
  });
  record(w, id, c.slide, anchor, shape.box, paras, paragraphs);
  return null;
}
