// set_footers: the deck's footer and slide numbers, through the deck's own places. The words go into the footer place
// of every master and layout, a layout but a title slide's that lacks a place its master has gains it
// (footer-places.ts), and the master's p:hf says what a slide made later gets. Then each slide shows them as a new
// slide does (new-slide.ts madeXml): its own place, with no box of its own, the number a field that counts itself. A
// title slide gains none unless asked; a footer of several paragraphs is the slide's own and stays; `off` takes every
// slide's number away. Where no master, layout or slide holds the place asked for, refused: a master gains none.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, SlideKey, SlideOp } from "@agentic-office/types";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import type { PartPlan } from "../../deck-write/parts.ts";
import {
  layoutOf,
  masterOf,
  type DeckModel,
  type LayoutModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "../../pml/index.ts";
import { footersOn, isTitleLayout, showsPlace } from "../../pieces/footers-on.ts";
import { plainText } from "../../pieces/text.ts";
import { A, attr, kid, kids, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { escapeText } from "../../xml/escape.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { SlideChain } from "./chain.ts";
import { gainedPlaces, placeOf, plainPrefixes, switched, type FootType } from "./footer-places.ts";
import { frontOf } from "./layout-write.ts";
import { madeXml, type PlaceFrom } from "./new-slide.ts";
import { invalid, masterLabelled } from "./resolve.ts";

type SetFooters = Extract<SlideOp, { op: "set_footers" }>;

const NAME: Readonly<Record<FootType, string>> = { dt: "date", ftr: "footer", sldNum: "slide number" };

const langOf = (t: XmlTokens): string => /\slang="([^"]+)"/u.exec(t.source)?.[1] ?? "en-US";

const slice = (t: XmlTokens, el: number | undefined): string => {
  if (el === undefined) return "";
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};

/** A place's paragraphs as one that holds `text`, in the first one's own look; null where they say it already. */
function wordsSplice(
  t: XmlTokens,
  place: Pick<PieceModel, "text" | "src">,
  text: string,
): XmlSplice | null {
  const said = place.text?.paragraphs ?? [];
  if (said.length === 1 && said.map(plainText).join("") === text) return null;
  const body = kid(t, place.src.token, "txBody", P);
  const paras = body === undefined ? [] : kids(t, body, "p", A);
  const [first, last] = [paras[0], paras.at(-1)];
  if (first === undefined || last === undefined || !plainPrefixes(t)) return null;
  const run = kid(t, first, "r", A);
  const look = run === undefined ? undefined : kid(t, run, "rPr", A);
  const rPr = look === undefined ? `<a:rPr lang="${langOf(t)}" dirty="0"/>` : slice(t, look);
  const para =
    `<a:p>${slice(t, kid(t, first, "pPr", A))}<a:r>${rPr}` +
    `<a:t>${escapeText(text)}</a:t></a:r></a:p>`;
  return { from: elementRange(t, first).from, to: elementRange(t, last).to, text: para };
}

/** The master's place of the type, which a layout's takes its look from where it states none. */
export function placeFrom(plan: PartPlan, master: MasterModel | null, type: string): PlaceFrom | null {
  const ph = master?.placeholders.find((p) => p.type === type);
  return master === null || ph === undefined ? null : { t: plan.tokens(master.part), ph };
}

/**
 * A slide's new place of `type` in front of its pieces, made from its layout's: its XML with shape id `id`; null where
 * the layout has none, or a part is in other prefixes.
 */
export function slidePlace(
  chain: SlideChain,
  plan: PartPlan,
  slide: SlideModel,
  type: FootType,
  id: number,
  words: string | null,
): string | null {
  const { deck } = chain.state;
  const layout = layoutOf(deck, slide);
  const ph = layout === null ? undefined : placeOf(layout, type);
  const t = plan.tokens(slide.part);
  if (layout === null || ph === undefined || !plainPrefixes(t)) return null;
  const lt = plan.tokens(layout.part);
  if (!plainPrefixes(lt)) return null;
  const at = { layoutTokens: lt, lang: langOf(t), number: deck.slides.indexOf(slide) + 1 };
  const said = words === null ? null : escapeText(words);
  return madeXml(at, ph, id, said, placeFrom(plan, masterOf(deck, slide), type));
}

/** What the op asks of a slide of the layout: the places it is to show. */
function wanted(op: SetFooters, layout: LayoutModel | null): FootType[] {
  const title = layout !== null && isTitleLayout(layout);
  const numbers = op.numbers === "on, title slides too" || (op.numbers === "on" && !title);
  return [
    ...(op.footer !== undefined && !title ? (["ftr"] as const) : []),
    ...(numbers ? (["sldNum"] as const) : []),
  ];
}

/** Why the op cannot be written: a place it asks for that no master, layout or slide of `masters` holds. */
function noPlace(
  chain: SlideChain,
  masters: readonly MasterModel[],
  op: SetFooters,
  index: number,
): RefusalReason | null {
  const parts = new Set(masters.map((m) => m.part));
  const slides = chain.state.deck.slides.filter((s) => parts.has(s.master));
  const asked: (readonly [FootType, string])[] = [
    ...(op.footer === undefined ? [] : [["ftr", "footer"] as const]),
    ...(op.numbers === undefined || op.numbers === "off" ? [] : [["sldNum", "numbers"] as const]),
  ];
  for (const [type, key] of asked) {
    const held =
      slides.some((s) => showsPlace(s, type)) ||
      masters.some((m) => [m, ...m.layouts].some((x) => placeOf(x, type) !== undefined));
    if (!held)
      return invalid(
        `ops[${index}].footers.${key}`,
        `the deck has no ${NAME[type]} place: no master and no layout holds one, and a save makes none on a master`,
        `a ${NAME[type]} place on the slide master, which PowerPoint adds under View > Slide Master > Master Layout`,
      );
  }
  return null;
}

/**
 * "Show the header and footer placeholders on the title slides" (pml.xsd CT_Presentation), true where absent, set where
 * a title slide of `layout`, or any for null, gains one; null where nothing is to set.
 */
export function titlesShown(deck: DeckModel, plan: PartPlan, layout: LayoutModel | null): XmlSplice | null {
  const t = plan.tokens(deck.part);
  const shown = attr(t, t.root, "showSpecialPlsOnTitleSld");
  const off = shown === "0" || shown === "false";
  return off && (layout === null || isTitleLayout(layout))
    ? setAttribute(t, t.root, "showSpecialPlsOnTitleSld", "1")
    : null;
}

/**
 * The masters' and layouts' part of the op, by part: the words, the places gained, and what a slide made later gets.
 */
function designEdits(
  plan: PartPlan,
  chain: SlideChain,
  masters: readonly MasterModel[],
  op: SetFooters,
): (readonly [PartName, XmlSplice])[] {
  const { deck } = chain.state;
  const out: (readonly [PartName, XmlSplice])[] = [];
  for (const m of masters) {
    const mt = plan.tokens(m.part);
    const has = (type: FootType): boolean =>
      [m, ...m.layouts].some((x) => placeOf(x, type) !== undefined);
    const to = {
      ...(op.footer === undefined || !has("ftr") ? {} : { ftr: true }),
      ...(op.numbers === undefined || !has("sldNum") ? {} : { sldNum: op.numbers !== "off" }),
    };
    for (const s of switched(mt, footersOn(deck, m), to)) out.push([m.part, s]);
    if (op.footer !== undefined)
      for (const x of [m, ...m.layouts]) {
        const ph = placeOf(x, "ftr");
        const s = ph === undefined ? null : wordsSplice(plan.tokens(x.part), ph, op.footer);
        if (s !== null) out.push([x.part, s]);
      }
    for (const l of m.layouts) {
      const tokens = { master: mt, layout: plan.tokens(l.part) };
      const s = gainedPlaces(m, l, tokens, wanted(op, l), op.footer ?? "");
      if (s !== null) out.push([l.part, s]);
    }
  }
  const titles = op.numbers === "on, title slides too" ? titlesShown(deck, plan, null) : null;
  if (titles !== null) out.push([deck.part, titles]);
  return out;
}

/** A unit the slides' part of the op makes, for the chain's anchors. */
export interface NewPlace {
  readonly anchor: AnchorId;
  readonly slide: AnchorId;
  readonly key: SlideKey;
}

/** The slides' part of the op: each footer's words, and each place the slide lacks. */
function slideEdits(
  plan: PartPlan,
  chain: SlideChain,
  masters: readonly MasterModel[],
  op: SetFooters,
  id: OpId,
): { readonly made: NewPlace[]; readonly worded: AnchorId[] } {
  const bound = chain.bound();
  const issued = issuedBy(chain.state.anchors);
  const made: NewPlace[] = [];
  const worded: AnchorId[] = [];
  for (const slide of chain.state.deck.slides) {
    if (!masters.some((m) => m.part === slide.master)) continue;
    const t = plan.tokens(slide.part);
    slide.pieces.forEach((p, k) => {
      const own = p.placeholder?.type === "ftr" && (p.text?.paragraphs.length ?? 0) <= 1;
      const s = own && op.footer !== undefined ? wordsSplice(t, p, op.footer) : null;
      const anchor = s === null ? null : bound.anchorOf(slide.key, "piece", [k]);
      if (s === null || anchor === null) return;
      plan.splice(slide.part, s);
      worded.push(anchor);
    });
    const on = bound.anchorOf(slide.key, "slide", []);
    const lacks = wanted(op, layoutOf(chain.state.deck, slide)).filter((x) => !showsPlace(slide, x));
    if (on === null) continue;
    let shape = topShapeId(t);
    const xml = lacks.map((type) => {
      const one = slidePlace(chain, plan, slide, type, shape + 1, op.footer ?? null);
      if (one === null) return "";
      shape++;
      const anchor = mintForOp(chain.ctx.proposal, id, 0x8000 + made.length, issued);
      issued.add(anchor);
      made.push({ anchor, slide: on, key: slide.key });
      return one;
    });
    const at = frontOf(t);
    if (xml.join("") !== "") plan.splice(slide.part, { from: at, to: at, text: xml.join("") });
  }
  return { made, worded };
}

/** Every slide's number place, as a deletion names it. */
const numbersOn = (
  chain: SlideChain,
  masters: readonly MasterModel[],
): { readonly anchor: AnchorId; readonly expect: string }[] => {
  const bound = chain.bound();
  return chain.state.deck.slides
    .filter((s) => masters.some((m) => m.part === s.master))
    .flatMap((s) =>
      s.pieces.flatMap((p, k) => {
        const anchor = p.placeholder?.type === "sldNum" ? bound.anchorOf(s.key, "piece", [k]) : null;
        return anchor === null ? [] : [{ anchor, expect: p.name }];
      }),
    );
};

/** The step's new places in the chain: their anchors, their lines in the receipt, and their fit. */
export function placed(
  chain: SlideChain,
  plan: PartPlan,
  made: readonly NewPlace[],
  id: OpId,
): RefusalReason | null {
  const s = chain.step(plan, () => ({
    moved: [],
    made: made.map((m) => ({ op: id, anchor: m.anchor, kind: "piece", to: { lastIn: m.slide } })),
    slides: [],
    removed: [],
  }));
  if (!s.ok) return s.reason;
  for (const m of made) {
    const slide = chain.state.deck.slides.findIndex((x) => x.key === m.key) + 1;
    chain.made.push({ op: id, anchor: m.anchor, kind: "piece", slide, label: "", from: null });
    chain.fitted.add(m.anchor);
  }
  return null;
}

function saidOf(chain: SlideChain, op: SetFooters): string[] {
  const on = (type: FootType): string => {
    const ns = chain.state.deck.slides.flatMap((s, i) => (showsPlace(s, type) ? [i + 1] : []));
    if (ns.length === 0) return "no slide yet, and on the slides added later";
    return `slide${ns.length === 1 ? "" : "s"} ${ns.join(", ")}`;
  };
  const numbers =
    op.numbers === "off"
      ? "slide numbers off: no slide shows one"
      : `slide numbers on ${on("sldNum")}, each a field that counts itself`;
  return [
    ...(op.footer === undefined ? [] : [`footer "${op.footer}" on ${on("ftr")}`]),
    ...(op.numbers === undefined ? [] : [numbers]),
  ];
}

export function setFooters(
  chain: SlideChain,
  op: SetFooters,
  index: number,
  id: OpId,
): RefusalReason | null {
  const { deck } = chain.state;
  const named = op.master === undefined ? null : masterLabelled(deck.masters, op.master);
  if (op.master !== undefined && named === null)
    return invalid(
      `ops[${index}].master`,
      `no master is labelled "${op.master}"`,
      `one of ${deck.masters.map((m) => `"${m.label}"`).join(", ")}`,
    );
  const of = (): MasterModel[] =>
    chain.state.deck.masters.filter((m) => named === null || m.part === named.part);
  const no = noPlace(chain, of(), op, index);
  if (no !== null) return no;
  const design = chain.plan();
  const edits = designEdits(design, chain, of(), op);
  for (const [part, s] of edits) design.splice(part, s);
  const first = edits.length === 0 ? null : chain.step(design);
  if (first?.ok === false) return first.reason;
  const plan = chain.plan();
  const { made, worded } = slideEdits(plan, chain, of(), op, id);
  const r = made.length + worded.length === 0 ? null : placed(chain, plan, made, id);
  if (r !== null) return r;
  for (const anchor of worded) {
    chain.name({ op: id, anchor, kind: "piece", box: null });
    chain.fitted.add(anchor);
  }
  const targets = op.numbers === "off" ? numbersOn(chain, of()) : [];
  const off = targets.length === 0 ? null : chain.write([{ op: "delete_units", targets }], id);
  if (off !== null) return off;
  if (edits.length + made.length + worded.length + targets.length === 0)
    return { code: "no_change", index, why: "already_formatted" };
  chain.said.push(...saidOf(chain, op));
  return null;
}
