// add_slide: a layout of the master of the slide before the new one (slide 1's when it lands at the start), or of
// `master`; its placeholders made (new-slide.ts); the slide related to its layout, listed after `after` or first, and
// in the section of the slide before it, or the one `section` names, made new or beside it. Then each `fill` entry
// is put into the placeholder of that name, and `notes` into the slide's notes, through core/deck-write's
// insert_paragraphs, which gives new text its class's look, the habit's values stated where the class keeps one, so
// a new slide matches the slides before it. A `date` or `footer` of words goes into the one a neighbour gives the
// slide, a footer into the one its layout gives it too. No text box is made. With classes off a new slide takes only the
// layout.
import type { RefusalReason } from "@agentic-office/contracts";
import type {
  AnchorId,
  ChartFill,
  NewParagraph,
  NewTable,
  OpId,
  SlideOp,
} from "@agentic-office/types";
import type { DeckTextOp } from "../../deck-write/apply.ts";
import { mintSlideForOp } from "../../anchors/deck-mint.ts";
import { issuedBy } from "../../anchors/mint.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { landingSection, sectionSplices } from "../../deck-refs/sections.ts";
import { relType } from "../../deck-write/parts.ts";
import { nextPartName, relativeTarget } from "../../opc/edits.ts";
import { relationshipsPartOf } from "../../opc/index.ts";
import { footersOn, footerWords, isTitleLayout } from "../../pieces/footers-on.ts";
import { placeClasses } from "../../pieces/places.ts";
import {
  placeholderName,
  type LayoutModel,
  type MasterModel,
  type PlaceholderModel,
  type SlideModel,
} from "../../pml/index.ts";
import { A, P, R } from "../../pml/xml.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { fault, type SlideChain } from "./chain.ts";
import { creationIdFor } from "./duplicate.ts";
import { placeFrom } from "./footers.ts";
import { inkPlaces } from "./ground-ink.ts";
import { FOOTERS, newSlideRels, newSlideXml, SLIDE_TYPE, type FootWords } from "./new-slide.ts";
import { landedAt, landingAfter, type Landing } from "./place.ts";
import { idSplices, insertSlideEntry, newSlideId } from "./pres.ts";
import { invalid, layoutNamed, layoutNotFound, masterLabelled } from "./resolve.ts";
import { editSection } from "./sections.ts";
import { languageBeside } from "../../deck-write/language-beside.ts";

type Add = Extract<SlideOp, { op: "add_slide" }>;

const fold = (s: string): string => s.trim().toLowerCase();

function masterFor(chain: SlideChain, op: Add, l: Landing): MasterModel | RefusalReason {
  const deck = chain.state.deck;
  if (op.master !== undefined)
    return (
      masterLabelled(deck.masters, op.master) ??
      invalid(
        "master",
        `no master is labelled "${op.master}"`,
        `one of ${deck.masters.map((m) => `"${m.label}"`).join(", ")}`,
      )
    );
  const before = deck.slides.find((s) => s.key === l.prev) ?? deck.slides[0];
  const m = deck.masters.find((x) => x.part === before?.master) ?? deck.masters[0];
  if (m === undefined) return fault("the deck has no master");
  // A deck LibreOffice wrote has a master a layout, so the layout named is most often another master's.
  return layoutNamed(m, op.layout) !== null
    ? m
    : (deck.masters.find((x) => layoutNamed(x, op.layout) !== null) ?? m);
}

/** The deck's slides, nearest the new one's landing first, those before it first. */
function nearest(chain: SlideChain, l: Landing): SlideModel[] {
  const slides = chain.state.deck.slides;
  const at = l.prev === null ? 0 : slides.findIndex((s) => s.key === l.prev) + 1;
  return [...slides.slice(0, at).reverse(), ...slides.slice(at)];
}

/** A neighbour's date, footer and slide-number placeholders that name no relationship, in the deck's prefixes. */
function carried(
  chain: SlideChain,
  n: SlideModel | null,
): { piece: SlideModel["pieces"][number]; t: XmlTokens }[] {
  if (n === null) return [];
  const t = chain.plan().tokens(n.part);
  if (prefixFor(t, P) !== "p" || prefixFor(t, A) !== "a") return [];
  const rPfx = prefixFor(t, R);
  return n.pieces.flatMap((piece) => {
    if (piece.placeholder === null || !FOOTERS.has(piece.placeholder.type)) return [];
    const xml = t.source.slice(piece.src.from, piece.src.to);
    return rPfx !== null && xml.includes(` ${rPfx}:`) ? [] : [{ piece, t }];
  });
}

/**
 * With no neighbour to copy, the footer and slide number its master turns on (footers-on.ts), from the layout, in the
 * a: and p: prefixes: a starter's deck numbers its content slides from the first. A title slide gets none, as a
 * deck-wide footer or number leaves it out. The date and the header are never made.
 */
function madeFooters(
  chain: SlideChain,
  master: MasterModel,
  layout: LayoutModel,
  n: SlideModel | null,
): PlaceholderModel[] {
  const hf = footersOn(chain.state.deck, master);
  if (n !== null || hf === null || isTitleLayout(layout)) return [];
  const t = chain.plan().tokens(layout.part);
  if (prefixFor(t, P) !== "p" || prefixFor(t, A) !== "a") return [];
  return layout.placeholders.filter(
    (p) => (p.type === "ftr" && hf.ftr) || (p.type === "sldNum" && hf.sldNum),
  );
}

const langOf = (chain: SlideChain, n: SlideModel | null): string => {
  const plan = chain.plan();
  return languageBeside({ ...chain.state, tokens: (part) => plan.tokens(part) }, n ?? chain.state.deck.slides[0] ?? null);
};

const FOOT_WORDS: Readonly<Record<string, "dt" | "ftr">> = { date: "dt", footer: "ftr" };

/** The fill without the words it gives the date and footer the slide shows, `types` its placeholders', and those words. */
function footFill(op: Add, types: readonly (string | undefined)[]): { readonly op: Add; readonly words: FootWords } {
  const words: { dt?: string; ftr?: string } = {};
  const fill = Object.entries(op.fill).filter(([k, v]) => {
    const type = FOOT_WORDS[fold(k)];
    if (type === undefined || typeof v !== "string" || !types.includes(type)) return true;
    words[type] = v;
    return false;
  });
  return { op: { ...op, fill: Object.fromEntries(fill) }, words };
}

/** The fill's keys, and the names of the placeholders the slide is made without, checked against the layout's placeholder names. */
function fillProblem(
  op: Add,
  layout: { name: string; placeholders: readonly PlaceholderModel[] },
): RefusalReason | null {
  const names = layout.placeholders
    .filter((p) => !FOOTERS.has(p.type))
    .map((p) => p.name as string);
  for (const key of [...Object.keys(op.fill), ...(op.leave ?? [])])
    if (!names.some((n) => fold(n) === fold(key)))
      return { code: "placeholder_not_found", layout: layout.name, name: key, placeholders: names };
  return null;
}

const paragraphsOf = (v: string | readonly (string | NewParagraph)[]): NewParagraph[] =>
  (typeof v === "string" ? [v] : v).flatMap((x) =>
    typeof x === "string" ? (x === "" ? [] : [{ text: x }]) : [x],
  );

const isTable = (v: Add["fill"][string]): v is { readonly table: NewTable } =>
  typeof v === "object" && "table" in v;

/** The fill and notes as core/deck-write's inserts into the new slide; a table or chart fill as its new piece. */
function inserts(chain: SlideChain, op: Add, slide: SlideModel): DeckTextOp[] {
  const bound = chain.bound();
  const out: DeckTextOp[] = [];
  for (const [key, value] of Object.entries(op.fill)) {
    const i = slide.pieces.findIndex(
      (p) => fold(placeholderName(chain.state.deck, slide, p) ?? "") === fold(key),
    );
    const anchor = i < 0 ? null : bound.anchorOf(slide.key, "piece", [i]);
    const own = bound.anchorOf(slide.key, "slide", []);
    if (isChart(value)) {
      if (own !== null) out.push(chartInto(own, key, value));
      continue;
    }
    if (isTable(value)) {
      if (anchor !== null) out.push({ op: "add_table", anchor, box: null, ...value.table });
      continue;
    }
    const paragraphs = paragraphsOf(value);
    if (anchor !== null && paragraphs.length > 0)
      out.push({ op: "insert_paragraphs", anchor, where: "end", paragraphs });
  }
  const notes = bound.anchorOf(slide.key, "notes", [-1]);
  const lines = op.notes === null ? [] : op.notes.split(/\r?\n/u).filter((x) => x !== "");
  if (notes !== null && lines.length > 0)
    out.push({
      op: "insert_paragraphs",
      anchor: notes,
      where: "end",
      paragraphs: lines.map((text) => ({ text })),
    });
  return out;
}

/** A new table or chart: written once the slide's words are, as its place starts under the lines its title takes. */
const isPiece = (op: DeckTextOp): boolean => op.op === "add_table" || op.op === "add_chart";

/** The fill written into the new slide, then the section its `section` names made from it. */
function filled(
  chain: SlideChain,
  op: Add,
  slide: SlideModel,
  at: { readonly anchor: AnchorId; readonly make: string | undefined },
  id: OpId,
): RefusalReason | null {
  const ops = inserts(chain, op, slide);
  for (const part of [ops.filter((o) => !isPiece(o)), ops.filter(isPiece)]) {
    const no = part.length === 0 ? null : chain.write(part, id);
    if (no !== null) return no;
  }
  if (at.make === undefined) return null;
  const start = { op: "section_start", name: at.make, slide: at.anchor, expect: "" } as const;
  return editSection(chain, start, 0, id);
}

const isChart = (v: Add["fill"][string]): v is ChartFill => typeof v === "object" && "chart" in v;

const chartInto = (slide: AnchorId, into: string, c: ChartFill): DeckTextOp => ({
  op: "add_chart",
  kind: c.chart,
  slide,
  into,
  box: null,
  title: c.title ?? null,
  categories: c.categories,
  series: c.series,
  alt: c.alt ?? null,
  numberFormat: c.numberFormat ?? null,
  ...(c.stack === undefined ? {} : { stack: c.stack }),
  ...(c.seriesPlaces === undefined ? {} : { places: c.seriesPlaces }),
  ...(c.axes === undefined ? {} : { axes: c.axes }),
});

export function addSlide(chain: SlideChain, op: Add, id: OpId): RefusalReason | null {
  const deck = chain.state.deck;
  const l = landingAfter(chain, op.after === "start" ? null : op.after, null);
  const master = masterFor(chain, op, l);
  if ("code" in master) return master;
  const layout = layoutNamed(master, op.layout);
  if (layout === null) return layoutNotFound(deck.masters, master, op.layout);
  // The slide whose footers a new slide of this layout carries: the nearest of that layout.
  const near = nearest(chain, l);
  const n = near.find((s) => s.layout === layout.part) ?? null;
  const from = carried(chain, n);
  const made = madeFooters(chain, master, layout, n);
  const foot = footFill(op, [...from.map((c) => c.piece.placeholder?.type), ...made.map((p) => p.type)]);
  const bad = fillProblem(foot.op, layout);
  if (bad !== null) return bad;
  const section = landingSection(deck, l.prev, l.next, op.section);
  if (!section.ok) return section.reason;
  const plan = chain.plan();
  const prev = deck.slides.find((s) => s.key === l.prev) ?? null;
  const places = chain.ctx.classes ? placeClasses(deck).places : [];
  const habit = (ph: PlaceholderModel): ReturnType<Parameters<typeof newSlideXml>[0]["habit"]> =>
    places.find(
      (p) =>
        p.master === master.part &&
        p.layout === layout.name &&
        p.placeholder === ph.name &&
        p.source === "habit",
    )?.box ?? null;
  const part = nextPartName(chain.state.doc, "/ppt/slides/", "slide", "xml", chain.used());
  const left = new Set((op.leave ?? []).map(fold));
  const xml = newSlideXml({
    layoutTokens: plan.tokens(layout.part),
    layout,
    leaves: (ph) => left.has(fold(ph.name)),
    lang: langOf(chain, n ?? prev),
    habit,
    carried: from,
    words: foot.words,
    made,
    from: (ph) => placeFrom(plan, master, ph.type),
    // A master with no p:hf: a made footer says what the nearest footer says, as the layout's may say nothing.
    footer: foot.words.ftr ?? (master.hf === null ? footerWords(near) : null),
    number: l.prev === null ? 1 : deck.slides.findIndex((s) => s.key === l.prev) + 2,
    creationId: prev?.creationId == null ? null : creationIdFor(chain, id, deck),
  });
  plan.add(part, xml, SLIDE_TYPE);
  plan.add(relationshipsPartOf(part), newSlideRels(relativeTarget(part, layout.part)), null);
  const key = newSlideId(deck);
  const rel = plan.relate(deck.part, relType("slide"), { part });
  const t = plan.tokens(deck.part);
  plan.splice(deck.part, insertSlideEntry(t, l.prev, key, rel));
  for (const s of [...idSplices(t), ...sectionSplices(t, key, section.section, l.prev)]) plan.splice(deck.part, s);
  const step = chain.step(plan, (next) => {
    const s = next.slides.find((x) => x.key === key);
    const entries =
      s === undefined
        ? []
        : mintSlideForOp(next, s, chain.ctx.proposal, id, issuedBy(chain.state.anchors));
    return {
      moved: [],
      made: [],
      slides: entries.length === 0 ? [] : [{ op: id, entries }],
      removed: [],
    };
  });
  if (!step.ok) return step.reason;
  const slide = chain.state.deck.slides.find((x) => x.key === key);
  const anchor = slide === undefined ? null : chain.slideAnchor(key);
  if (slide === undefined || anchor === null)
    return fault(`the new slide ${key} is not in the deck`);
  const number = chain.state.deck.slides.indexOf(slide) + 1;
  for (const e of chain.state.anchors.entries)
    if (e.slide === key)
      chain.made.push({
        op: id,
        anchor: e.anchor,
        kind: e.kind,
        slide: number,
        label: "",
        from: null,
      });
  chain.fitAll(key);
  landedAt(chain, anchor, l, true);
  chain.row(id, anchor, "added");
  // Carried from a slide with a background of its own, they may be in the colour that reads there.
  const plain = from.length === 0 ? [] : inkPlaces(chain, anchor, id, true);
  if ("code" in plain) return plain;
  return filled(chain, foot.op, slide, { anchor, make: section.make }, id);
}
