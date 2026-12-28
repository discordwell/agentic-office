// add_shapes: shapes with text on a slide, each at its own box or laid out evenly by an arrangement across the
// area the call sends, the empty content placeholder's place (which they take), or the master's content area; a
// timeline as a line, a marker per step and its text above and below. Colours are theme colours by name
// (paint.ts); text is in the theme's body font, or the one the
// deck's slides show in its place (pieces/shown-face.ts), measured for fit after the write like any text. A group holds them
// when the call names one, and always for a timeline, so they move as one piece. Cards in a row, column or grid,
// and a timeline's texts, are put on shared lines by line-up.ts. A composed op (parts, or pieces with named parts)
// is compose/plan.ts's, always in one group; its tables and charts are written after the group by their own
// writers (compose/frames.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddShapes, Box, NewShape, OpId } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { A, P } from "../../pml/xml.ts";
import { clearParts, placeOf, type Placed } from "../content-area.ts";
import { deletePiece } from "../delete.ts";
import { facesOn } from "../east-asian-face.ts";
import { followsNew } from "../table/follow.ts";
import { ownCards } from "../own-cards/index.ts";
import { wrongUnit } from "../target.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { around, evenly, ownBoxes, timeline } from "./arrange.ts";
import { writeFrames, type FrameAt } from "./compose/frames.ts";
import { composedPlace, planComposed } from "./compose/plan.ts";
import { linedOr, lineUpCards, lineUpSteps, type Laid } from "./line-up.ts";
import { shapeKind } from "./kinds.ts";
import { paintOf, textOn, type Drawn } from "./paint.ts";
import { told, type Item } from "./told.ts";
import { cxnXml, groupXml, spXml, wordsAlone, type Para, type Px, type SpSpec } from "./xml.ts";
import { languageBeside, languageOn, spokenBeside } from "../language-beside.ts";

const GAP = 228_600;
const inches = (e: number): string => (e / 914_400).toFixed(2);
const ALIGN = { left: "l", center: "ctr", right: "r" } as const;

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

interface Ctx {
  readonly w: DeckWork;
  readonly op: AddShapes;
  readonly index: number;
  readonly at: Placed;
  readonly x: Px;
}

/** A colour the call sends, its default where it sends none, or the refusal; `free`: six hex digits as they are. */
function paint(
  c: Ctx,
  sent: string | null,
  fallback: Drawn,
  path: string,
  what: "color" | "fill",
  free = false,
): Drawn | RefusalReason {
  if (sent === null) return fallback;
  if (free && /^[0-9a-f]{6}$/iu.test(sent)) return { rgb: sent.toUpperCase() };
  return paintOf(c.w, c.at.slide.slide, sent, path, what, null);
}

/** A shape's paragraphs with their looks, on its fill. */
function parasOf(
  c: Ctx,
  s: NewShape,
  j: number,
  fill: Drawn,
  base: Partial<Para>,
): Para[] | RefusalReason {
  const free = s.preset !== undefined;
  const color = paint(
    c,
    s.color,
    base.color ?? textOn(c.w, c.at.slide.slide, fill),
    `ops[${c.index}].shapes[${j}].color`,
    "color",
    free,
  );
  if (typeof color !== "string" && "code" in color) return color;
  const out: Para[] = [];
  for (const [k, q] of s.paragraphs.entries()) {
    const own = paint(c, q.color, color, `ops[${c.index}].shapes[${j}].text[${k}].color`, "color");
    if (typeof own !== "string" && "code" in own) return own;
    out.push({
      ...wordsAlone(q),
      sizePt: q.sizePt ?? s.sizePt ?? base.sizePt ?? null,
      bold: q.bold ?? s.bold ?? base.bold ?? false,
      color: own,
      align: s.align === null ? (base.align ?? "ctr") : ALIGN[s.align],
    });
  }
  return out;
}

function shapeItem(c: Ctx, s: NewShape, j: number, box: Box): Item | RefusalReason {
  const id = c.w.shapeIds.next(c.at.slide.slide.part, c.w.plan.tokens(c.at.slide.slide.part));
  const kind = shapeKind(s);
  const name = `${kind.name} ${id - 1}`;
  if (s.geometry === "line" || s.geometry === "arrow") {
    if (s.paragraphs.some((q) => q.text !== ""))
      return invalid(
        `ops[${c.index}].shapes[${j}].text`,
        "a line holds no text",
        'a shape such as "rounded" for text',
      );
    const line = paint(
      c,
      s.line ?? s.fill,
      { ref: "accent1" },
      `ops[${c.index}].shapes[${j}].line`,
      "fill",
    );
    if (typeof line !== "string" && "code" in line) return line;
    const xml = cxnXml(c.x, { id, name, box, line, arrow: s.geometry === "arrow" });
    return { xml, box, label: kind.label, texts: [], id };
  }
  const free = s.preset !== undefined;
  const fill = paint(
    c,
    s.fill,
    { ref: s.geometry === "ellipse" ? "accent1" : "bg2" },
    `ops[${c.index}].shapes[${j}].fill`,
    "fill",
    free,
  );
  if (typeof fill !== "string" && "code" in fill) return fill;
  const line =
    s.line === null ? null : paint(c, s.line, "none", `ops[${c.index}].shapes[${j}].line`, "fill", free);
  if (line !== null && typeof line !== "string" && "code" in line) return line;
  const paras = parasOf(c, s, j, fill, {});
  if ("code" in paras) return paras;
  const sp: SpSpec = {
    id,
    name,
    prst: kind.prst,
    box,
    fill,
    line,
    paras,
    anchor: "ctr",
    fitUnsaid: free,
    textBox: false,
  };
  return {
    xml: spXml(c.x, sp),
    box,
    label: kind.label,
    texts: paras.map((q) => q.text),
    id,
    sp,
  };
}

/** A text box of the timeline: one step's first line above its marker, or the rest below. */
function stepBox(
  c: Ctx,
  s: NewShape,
  j: number,
  box: Box,
  part: "above" | "below",
): Item | RefusalReason | null {
  const shown = part === "above" ? s.paragraphs.slice(0, 1) : s.paragraphs.slice(1);
  if (shown.length === 0) return null;
  const paras = parasOf(
    c,
    { ...s, paragraphs: shown },
    j,
    "none",
    part === "above" ? { bold: true, sizePt: 18 } : { sizePt: 14 },
  );
  if ("code" in paras) return paras;
  const id = c.w.shapeIds.next(c.at.slide.slide.part, c.w.plan.tokens(c.at.slide.slide.part));
  const sp: SpSpec = {
    id,
    name: `TextBox ${id - 1}`,
    prst: "rect",
    box,
    fill: "none",
    line: null,
    paras,
    anchor: part === "above" ? "b" : "t",
    textBox: true,
  };
  return { xml: spXml(c.x, sp), box, label: "text box", texts: paras.map((q) => q.text), id, sp };
}

function timelineItems(c: Ctx, gap: number): Laid | RefusalReason {
  const n = c.op.shapes.length;
  if (n < 2)
    return invalid(`ops[${c.index}].shapes`, "a timeline of one step", "two steps or more");
  const t = timeline(c.at.box, n, gap);
  const lead = c.op.shapes[0];
  const line = paint(
    c,
    lead?.line ?? null,
    { ref: "accent1" },
    `ops[${c.index}].shapes[0].line`,
    "fill",
  );
  if (typeof line !== "string" && "code" in line) return line;
  const part = c.at.slide.slide.part;
  const lineId = c.w.shapeIds.next(part, c.w.plan.tokens(part));
  const items: Item[] = [
    {
      xml: cxnXml(c.x, {
        id: lineId,
        name: `Straight Arrow Connector ${lineId - 1}`,
        box: t.line,
        line,
        arrow: true,
      }),
      box: t.line,
      label: "arrow",
      texts: [],
      id: lineId,
    },
  ];
  for (const [j, s] of c.op.shapes.entries()) {
    const fill = paint(c, s.fill, { ref: "accent1" }, `ops[${c.index}].shapes[${j}].fill`, "fill");
    if (typeof fill !== "string" && "code" in fill) return fill;
    const box = t.markers[j] ?? t.line;
    const id = c.w.shapeIds.next(part, c.w.plan.tokens(part));
    const xml = spXml(c.x, {
      id,
      name: `Oval ${id - 1}`,
      prst: "ellipse",
      box,
      fill,
      line: { ref: "bg1" },
      paras: [],
      anchor: "ctr",
      textBox: false,
    });
    items.push({ xml, box, label: "ellipse", texts: [], id });
  }
  const placed = { above: [] as number[], below: [] as number[] };
  for (const [j, s] of c.op.shapes.entries())
    for (const [where, boxes] of [
      ["above", t.above],
      ["below", t.below],
    ] as const) {
      const item = stepBox(c, s, j, boxes[j] ?? t.line, where);
      if (item !== null && "code" in item) return item;
      if (item === null) continue;
      placed[where].push(items.length);
      items.push(item);
    }
  const kit = { w: c.w, slide: c.at.slide.slide, x: c.x };
  return linedOr(items, lineUpSteps(kit, items, placed.above, placed.below));
}

const CARD: ReadonlySet<NewShape["geometry"]> = new Set(["rect", "roundRect"]);

/** Cards of a row, column or grid on shared lines; other shapes as laid out. */
function cardsOf(c: Ctx, items: readonly Item[], gap: number): Laid {
  const how = c.op.arrange;
  const cards = c.op.shapes.flatMap((s, j) => (s.box === null && CARD.has(s.geometry) ? [j] : []));
  if (how === null || how === "timeline" || cards.length === 0) return { items, lined: null };
  const place = (h: number): Box[] =>
    evenly(c.at.box, c.op.shapes.length, how, c.op.columns, gap, h);
  const kit = { w: c.w, slide: c.at.slide.slide, x: c.x };
  return linedOr(items, lineUpCards(kit, items, cards, place, c.op.height));
}

function itemsOf(c: Ctx): Laid | RefusalReason {
  const gap = c.op.gap ?? GAP;
  if (c.op.arrange === "timeline") return timelineItems(c, gap);
  const n = c.op.shapes.length;
  const loose = c.op.shapes.findIndex((s) => s.box === null);
  if (c.op.arrange === null && loose >= 0 && n > 1)
    return invalid(
      `ops[${c.index}].shapes[${loose}]`,
      "no x, y, w and h, and no arrange",
      '"arrange":"row", or each shape\'s x, y, w and h',
    );
  const how = c.op.arrange;
  const slot = how === null ? 0 : (evenly(c.at.box, n, how, c.op.columns, gap)[0]?.h ?? 0);
  if (c.op.height !== null && c.op.height > slot)
    return invalid(
      `ops[${c.index}].height`,
      `${inches(c.op.height)} in is taller than the area's ${inches(slot)} in for each row`,
      `at most ${inches(slot)} in, or an "at" box tall enough`,
    );
  const laid = how === null ? [c.at.box] : evenly(c.at.box, n, how, c.op.columns, gap, c.op.height);
  const items: Item[] = [];
  for (const [j, s] of c.op.shapes.entries()) {
    const item = shapeItem(c, s, j, s.box ?? laid[j] ?? c.at.box);
    if ("code" in item) return item;
    items.push(item);
  }
  return cardsOf(c, items, gap);
}

/** The language of a slide's words, as planned; undefined when its part names none. */
export const langNamed = (w: DeckWork, part: Placed["slide"]["slide"]["part"]): string | undefined => languageOn(part, (p) => w.plan.tokens(p));

/** The language of the words round new ones on a slide, as planned; undefined where none is marked. */
export const spokenOn = (w: DeckWork, slide: Placed["slide"]["slide"]): string | undefined => spokenBeside({ ...w.state, tokens: (p) => w.plan.tokens(p) }, slide);

/** The language new words on a slide are marked in. */
export const slideLang = (w: DeckWork, part: Placed["slide"]["slide"]["part"]): string =>
  languageBeside({ ...w.state, tokens: (p) => w.plan.tokens(p) }, w.state.deck.slides.find((s) => s.part === part) ?? null);

export function planAddShapes(
  w: DeckWork,
  op: AddShapes,
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const sent = op.area ?? ownBoxes(op);
  const at = placeOf(w, r.value, sent);
  if (at === "wrong")
    return wrongUnit(r.value, "a slide, or an empty content placeholder of one", null);
  if (at === "none")
    return invalid(
      `ops[${index}].at`,
      "the slide has no content area",
      'a box in inches: {"x":0.9,"y":2,"w":11.5,"h":4}',
    );
  const part = at.slide.slide.part;
  const t = w.plan.tokens(part);
  const p = prefixFor(t, P);
  const a = prefixFor(t, A);
  if (p === null || a === null)
    return { code: "core_fault", guard: "post_write_check", id: `prefixes of ${part}` };
  const x = { p: `${p}:`, a: `${a}:`, lang: slideLang(w, part), ...facesOn(w.state.deck, at.slide.slide) };
  // Composed pieces take the free part they fit best; other shapes, the largest.
  const parts = sent === null ? clearParts(w, at, index) : ([at] as const);
  if ("code" in parts) return parts;
  const free = op.rows === null || parts.length === 1 ? parts[0] : composedPlace({ w, op, index, x }, parts);
  return planAt({ w, op, index, at: free ?? parts[0], x }, id, t);
}

function planAt(c: Ctx, id: OpId, t: XmlTokens): RefusalReason | null {
  const { w, at, index } = c;
  // The group's id is taken before its members', as the shape ids of a slide run in the order they were made.
  const group = groupOf(c, t);
  const laid = laidOf(c);
  if ("code" in laid) return laid;
  // A lone table takes the empty placeholder's p:ph as deck.table's does; its writer deletes it.
  const lone =
    at.ph && laid.items.length === 0 && laid.frames.length === 1 && laid.frames[0]?.sized.table != null;
  if (at.placeholder !== null && !lone) {
    const gone = deletePiece(w, at.placeholder, index, id, !at.ph);
    if (gone !== null) return gone;
  }
  if (laid.items.length === 0) {
    if (laid.lined !== null) w.facts.said.push(laid.lined);
  } else toldItems(c, laid, id, group);
  if (laid.foot !== null) followsNew(w, id, at.slide.slide, laid.foot);
  return writeFrames(c, laid.frames, id, lone ? at.placeholder : null);
}

/** The group the op's items go in, named and with its id, when it names one, composes or draws a timeline. */
function groupOf(c: Ctx, t: XmlTokens): { readonly id: number; readonly name: string } | null {
  const op = c.op;
  const timelines = op.rows?.every((r) => r.parts.every((p) => p.arrange === "timeline")) ?? false;
  const name =
    op.group ??
    (timelines || op.arrange === "timeline" ? "Timeline" : op.rows !== null ? "Pieces" : null);
  return name === null ? null : { id: c.w.shapeIds.next(c.at.slide.slide.part, t), name };
}

type Composed = Laid & { readonly frames: readonly FrameAt[]; readonly foot: number | null };

/** The op's items laid out: composed, with its tables and charts, or arranged, with none. */
function laidOf(c: Ctx): Composed | RefusalReason {
  if (c.op.rows !== null) {
    const own = ownCards(c.w, c.op, c.at, c.x);
    return own === null ? planComposed(c) : { ...own, frames: [], foot: null };
  }
  const laid = itemsOf(c);
  return "code" in laid ? laid : { ...laid, frames: [], foot: null };
}

/** The items written and told, in their group when they have one. */
function toldItems(
  c: Ctx,
  laid: Laid,
  id: OpId,
  named: { readonly id: number; readonly name: string } | null,
): void {
  const { w, op, at } = c;
  const { items } = laid;
  const group = named === null ? null : { ...named, box: around(items.map((x) => x.box)) };
  const xml =
    group === null ? null : groupXml(c.x, { ...group, members: items.map((x) => x.xml).join("") });
  told(w, {
    op: id,
    slide: at.slide.slide,
    items,
    group,
    xml,
    where: at.where,
    arrange: op.arrange,
    lined: laid.lined,
  });
}
