// A slide's speaker notes as LibreOffice is to draw them: each paragraph and run stating the size, face, colour and
// spacing the notes page gives it. LibreOffice 24.2 reads a notes master for its boxes and not for its text style
// (p:notesStyle), so notes that state no size of their own are drawn at its own 20 pt, whatever the master says; a
// look stated on the text is drawn as stated (measured).
import type { OpenDocument } from "@agentic-office/contracts";
import type { Box, Emu, PartName } from "@agentic-office/types";
import { stateRun } from "../core/deck-write/class-look.ts";
import {
  attrOf,
  BULLETS,
  newEl,
  PPR_ATTRS,
  PPR_KIDS,
  RPR_ATTRS,
  withAttr,
  withKid,
  writeEl,
  type El,
} from "../core/deck-write/el.ts";
import { readPara, type Item, type Para } from "../core/deck-write/para.ts";
import { partXml } from "../core/opc/index.ts";
import {
  effectivePara,
  effectiveRun,
  type DeckModel,
  type EffectivePara,
  type EffectiveRun,
  type SlideModel,
} from "../core/pml/index.ts";
import type { ParagraphModel, RunProps, Spacing } from "../core/pml/model-text.ts";
import { A, attr, descendants, int, kid, kids, P } from "../core/pml/xml.ts";
import { escapeAttribute } from "../core/xml/escape.ts";
import type { XmlTokens } from "../core/xml/tokenize.ts";
import { unstated } from "../render/deck-copy.ts";

export interface NotesText {
  /** The slide's place in the deck, from 0. */
  readonly slide: number;
  readonly part: PartName;
  readonly t: XmlTokens;
  /** The notes text's shape on the notes slide, and its a:p elements. */
  readonly shape: number;
  readonly at: readonly number[];
  /** Its paragraphs, their looks stated. */
  readonly paras: readonly Para[];
  /** Its box: its own, else the notes master's; null when neither gives one. */
  readonly box: Box | null;
  /** The smallest size any of its words is set at, in points. */
  readonly smallest: number;
}

/** The placeholder type of a notes slide's shape, or null: ECMA-376 names an absent type obj. */
export function placeholderType(t: XmlTokens, shape: number): string | null {
  const nv = kid(t, shape, "nvSpPr", P);
  const nvPr = nv === undefined ? undefined : kid(t, nv, "nvPr", P);
  const ph = nvPr === undefined ? undefined : kid(t, nvPr, "ph", P);
  return ph === undefined ? null : (attr(t, ph, "type") ?? "obj");
}

const spacingXml = (pfx: string, local: string, s: Spacing): string =>
  `<${pfx}${local}>${
    "pct" in s
      ? `<${pfx}spcPct val="${Math.round(s.pct * 1000)}"/>`
      : `<${pfx}spcPts val="${Math.round(s.pts * 100)}"/>`
  }</${pfx}${local}>`;

function bulletXml(pfx: string, b: EffectivePara["bullet"]): { local: string; xml: string } | null {
  if (b.kind === "none") return { local: "buNone", xml: `<${pfx}buNone/>` };
  if (b.kind === "char")
    return { local: "buChar", xml: `<${pfx}buChar char="${escapeAttribute(b.char, '"')}"/>` };
  if (b.kind === "auto")
    return {
      local: "buAutoNum",
      xml: `<${pfx}buAutoNum type="${b.scheme}"${b.start === 1 ? "" : ` startAt="${b.start}"`}/>`,
    };
  return null;
}

/** The paragraph's a:pPr with what it leaves to the notes master stated. */
function statedPara(pPr: El | null, m: ParagraphModel, e: EffectivePara, pfx: string): El {
  const own = m.props;
  let out = pPr ?? newEl(`${pfx}pPr`);
  const attrs = { algn: e.align, marL: e.marL, indent: e.indent };
  for (const [name, value] of Object.entries(attrs)) out = withAttr(out, name, String(value), PPR_ATTRS);
  const spaces = [
    ["lnSpc", own.lineSpacing, e.lineSpacing],
    ["spcBef", own.before, e.before],
    ["spcAft", own.after, e.after],
  ] as const;
  for (const [local, mine, given] of spaces)
    if (mine === undefined)
      out = withKid(out, [local], A, { local, xml: spacingXml(pfx, local, given) }, PPR_KIDS);
  const bullet = own.bullet === undefined ? bulletXml(pfx, e.bullet) : null;
  return bullet === null ? out : withKid(out, BULLETS, A, bullet, PPR_KIDS);
}

/**
 * The run's a:rPr with what it leaves to the notes master stated. A theme's face goes by its name, as LibreOffice finds
 * no theme for a notes slide and draws "+mn-lt" in a face of its own; a link keeps the colour a link is drawn in.
 */
function statedRun(rPr: El | null, own: RunProps, e: EffectiveRun, pfx: string): El {
  const { color, ...rest } = unstated(own, e);
  const themed = own.font === undefined || "theme" in own.font;
  const look = {
    ...rest,
    ...(themed ? { face: { ref: { name: e.face }, name: e.face } } : {}),
    ...(color === undefined || own.link !== undefined ? {} : { color }),
  };
  return stateRun(rPr ?? newEl(`${pfx}rPr`), look, pfx);
}

function statedItem(x: Item, m: ParagraphModel, look: (run: number) => EffectiveRun, pfx: string): Item {
  const run = x.index === null ? undefined : m.runs[x.index];
  if (x.index === null || run === undefined || run.kind === "math") return x;
  if (x.kind === "run")
    return { ...x, rPr: statedRun(x.rPr, run.props, look(x.index), pfx), raw: null };
  if (x.props === undefined) return x;
  const rPr = statedRun(x.props.rPr, run.props, look(x.index), pfx);
  return { ...x, props: { ...x.props, rPr }, raw: `${x.props.before}${writeEl(rPr)}${x.props.after}` };
}

/** Every size the paragraph's a:rPr elements state, by `to`; an atom is written again round its own. */
export function resized(p: Para, to: (pt: number) => number): Para {
  const sized = (rPr: El): El => {
    const sz = Number(attrOf(rPr, "sz"));
    return sz > 0 ? withAttr(rPr, "sz", String(Math.round(to(sz / 100) * 100)), RPR_ATTRS) : rPr;
  };
  const items = p.items.map((x): Item => {
    if (x.kind === "run") return x.rPr === null ? x : { ...x, rPr: sized(x.rPr), raw: null };
    if (x.props?.rPr == null) return x;
    const rPr = sized(x.props.rPr);
    return { ...x, props: { ...x.props, rPr }, raw: `${x.props.before}${writeEl(rPr)}${x.props.after}` };
  });
  return { ...p, items, end: p.end === null ? null : sized(p.end) };
}

function boxOf(t: XmlTokens, shape: number, deck: DeckModel): Box | null {
  const spPr = kid(t, shape, "spPr", P);
  const xfrm = spPr === undefined ? undefined : kid(t, spPr, "xfrm", A);
  const off = xfrm === undefined ? undefined : kid(t, xfrm, "off", A);
  const ext = xfrm === undefined ? undefined : kid(t, xfrm, "ext", A);
  if (off !== undefined && ext !== undefined) {
    const at = (el: number, name: string): Emu => (int(attr(t, el, name)) ?? 0) as Emu;
    return { x: at(off, "x"), y: at(off, "y"), w: at(ext, "cx"), h: at(ext, "cy") };
  }
  return deck.notesMaster?.placeholders.find((p) => p.type === "body")?.box ?? null;
}

function notesOf(doc: OpenDocument, deck: DeckModel, slide: SlideModel, i: number): NotesText | null {
  const body = slide.notes?.body ?? null;
  if (slide.notes === null || body === null) return null;
  const read = partXml(doc, slide.notes.part);
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const shape = descendants(t, t.root, "sp", P).find((s) => placeholderType(t, s) === "body");
  const text = shape === undefined ? undefined : kid(t, shape, "txBody", P);
  const at = text === undefined ? [] : kids(t, text, "p", A);
  if (shape === undefined || at.length !== body.paragraphs.length) return null;
  const where = { notes: true } as const;
  let smallest = Number.POSITIVE_INFINITY;
  const paras = body.paragraphs.map((m, k): Para => {
    const p = readPara(t, at[k] ?? 0);
    const look = (run: number): EffectiveRun => effectiveRun(deck, slide, where, k, run);
    m.runs.forEach((r, j) => {
      if (r.kind === "text" && r.text.trim() !== "") smallest = Math.min(smallest, look(j).sizePt);
    });
    return {
      ...p,
      pPr: statedPara(p.pPr, m, effectivePara(deck, slide, where, k), p.pfx),
      items: p.items.map((x) => statedItem(x, m, look, p.pfx)),
      end: statedRun(p.end ?? newEl(`${p.pfx}endParaRPr`), m.end ?? {}, look(m.runs.length), p.pfx),
    };
  });
  if (smallest === Number.POSITIVE_INFINITY) return null;
  return { slide: i, part: slide.notes.part, t, shape, at, paras, box: boxOf(t, shape, deck), smallest };
}

/** The notes of each slide that has words in them, in slide order. */
export const notesTexts = (doc: OpenDocument, deck: DeckModel): NotesText[] =>
  deck.slides.flatMap((slide, i) => notesOf(doc, deck, slide, i) ?? []);
