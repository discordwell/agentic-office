// The deck as its notes pages are drawn from: a copy whose speaker notes state their looks (notes-text.ts), are a
// little smaller where that makes them fit, or go on on pages of their own. Such a page is the notes page of a slide
// the copy gains at its end, so no other slide's number changes: the slide's number and title in bold, then the rest
// of its notes the width of its notes box, with no picture of the slide. The file itself is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Box, Emu, PartName, SlideKey } from "@agentic-office/types";
import { newSlideId, insertSlideEntry } from "../core/deck-ops/slides/pres.ts";
import { SLIDE_TYPE } from "../core/deck-ops/slides/new-slide.ts";
import { titleText } from "../core/deck-refs/app-props.ts";
import { attrOf, newEl, readEl, withAttr, withKid, writeEl, type El } from "../core/deck-write/el.ts";
import { writePara, type Para } from "../core/deck-write/para.ts";
import { relType } from "../core/deck-write/parts.ts";
import {
  nextPartName,
  partXml,
  registryEdits,
  RelationshipIds,
  relationshipsOf,
  replaceParts,
  type NewRelationship,
  type PartEdit,
  type PartRegistry,
} from "../core/opc/index.ts";
import type { DeckModel, SlideModel } from "../core/pml/index.ts";
import { A, descendants, kid, P } from "../core/pml/xml.ts";
import { elementRange } from "../core/xml/access.ts";
import { escapeAttribute } from "../core/xml/escape.ts";
import { spliceXml, type XmlSplice } from "../core/xml/patch.ts";
import type { XmlTokens } from "../core/xml/tokenize.ts";
import { notesPages } from "./notes-split.ts";
import { placeholderType, resized, type NotesText } from "./notes-text.ts";
import type { Cut } from "./notes-room.ts";

/** How one slide's notes are drawn: as the notes page sets them, at a share of their size, or on from each cut. */
export type NotesAs = { readonly share: number } | { readonly cuts: readonly Cut[] };

export interface NotesCopy {
  readonly doc: OpenDocument;
  /** The slide, from 0, whose notes each page added at the end goes on with. */
  readonly added: readonly number[];
}

const NOTES_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
/** Shapes of a notes page that a page its text goes on to leaves out: the slide's picture and its number. */
const NOT_ON: ReadonlySet<string> = new Set(["sldImg", "sldNum"]);
const AUTOFIT: readonly string[] = ["noAutofit", "normAutofit", "spAutoFit"];
const BODY_KIDS: readonly string[] = ["prstTxWarp", ...AUTOFIT, "scene3d", "sp3d", "flatTx", "extLst"];

/** The space under the line a page of its own starts with, in points. */
const HEAD_AFTER = 6;

/** The text at the box's top, drawn at the size it states: LibreOffice makes a text that asks for it as small as fits. */
function plainBody(t: XmlTokens, text: number): XmlSplice[] {
  const el = kid(t, text, "bodyPr", A);
  if (el === undefined) return [];
  const own = readEl(t, el);
  const pfx = own.qname.replace(/bodyPr$/u, "");
  const none = { local: "noAutofit", xml: `<${pfx}noAutofit/>` };
  const top = withAttr(withKid(own, AUTOFIT, A, none, BODY_KIDS), "anchor", "t", []);
  return [{ ...elementRange(t, el), text: writeEl(top) }];
}

/** The notes slide's text with these paragraphs in place of its own. */
function textSplices(n: NotesText, paras: readonly Para[]): XmlSplice[] {
  const { t } = n;
  const text = kid(t, n.shape, "txBody", P);
  const first = n.at[0];
  const last = n.at.at(-1);
  if (text === undefined || first === undefined || last === undefined) return [];
  const from = elementRange(t, first).from;
  const to = elementRange(t, last).to;
  return [...plainBody(t, text), { from, to, text: paras.map(writePara).join("") }];
}

const headWords = (n: NotesText, slide: SlideModel): string => {
  const title = (titleText(slide) ?? "").replace(/\s*↵\s*/gu, " ").trim();
  return title === "" ? String(n.slide + 1) : `${n.slide + 1}  ${title}`;
};
const firstRun = (n: NotesText) => n.paras.flatMap((x) => x.items).find((x) => x.kind === "run");

/** How far down that line reaches on a page `width` points wide, with the space under it, in points. */
export function headHeight(n: NotesText, slide: SlideModel, width: number): number {
  const run = firstRun(n);
  const pt = run?.kind === "run" && run.rPr !== null ? Number(attrOf(run.rPr, "sz")) / 100 : n.smallest;
  // Bold letters are at most about 0.6 em wide on average: a long title is given the lines it may take.
  const lines = Math.ceil((headWords(n, slide).length * 0.6 * pt) / width);
  return lines * 1.25 * pt + HEAD_AFTER;
}

/** The line a page of its own starts with: the slide's number and title, as the notes' first words look, in bold. */
function headPara(n: NotesText, slide: SlideModel): Para {
  const p = n.paras[0] as Para;
  const run = firstRun(n);
  const rPr = withAttr(run?.kind === "run" && run.rPr !== null ? bare(run.rPr) : newEl(`${p.pfx}rPr`), "b", "1", ["b"]);
  const after = { local: "spcAft", xml: `<${p.pfx}spcAft><${p.pfx}spcPts val="${HEAD_AFTER * 100}"/></${p.pfx}spcAft>` };
  const pPr: El = { qname: `${p.pfx}pPr`, attrs: [["marL", "0"], ["indent", "0"]], kids: [{ ...after, ns: A }] };
  const text = headWords(n, slide);
  return {
    pfx: p.pfx,
    open: `<${p.pfx}p>`,
    pPr: withKid(pPr, [], A, { local: "buNone", xml: `<${p.pfx}buNone/>` }, ["spcAft", "buNone"]),
    def: p.def,
    items: [{ kind: "run", rPr, text, raw: null, index: null }],
    end: null,
    tail: [],
  };
}

/** A run's look with no link in it. */
const bare = (rPr: El): El => ({ ...rPr, kids: rPr.kids.filter((k) => !k.local.startsWith("hlink")) });

const xfrmXml = (pfx: string, b: Box): string =>
  `<${pfx}xfrm><${pfx}off x="${b.x}" y="${b.y}"/><${pfx}ext cx="${b.w}" cy="${b.h}"/></${pfx}xfrm>`;

/** The notes slide of a page the notes go on to: the slide's own, its picture and number gone, its text box `box`. */
function onNotes(n: NotesText, paras: readonly Para[], box: Box): string {
  const { t } = n;
  const gone = descendants(t, t.root, "sp", P)
    .filter((s) => NOT_ON.has(placeholderType(t, s) ?? ""))
    .map((s) => ({ ...elementRange(t, s), text: "" }));
  const spPr = kid(t, n.shape, "spPr", P);
  const place: XmlSplice[] = [];
  if (spPr !== undefined) {
    const own = readEl(t, spPr);
    const pfx = paras[0]?.pfx ?? "a:";
    const xfrm = { local: "xfrm", xml: xfrmXml(pfx, box) };
    place.push({ ...elementRange(t, spPr), text: writeEl(withKid(own, ["xfrm"], A, xfrm, ["xfrm"])) });
  }
  return spliceXml(t.source, [...gone, ...place, ...textSplices(n, paras)]);
}

const onSlide = (name: string): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  `<p:cSld name="${escapeAttribute(name, '"')}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>` +
  "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>";

/** The relationships of the slide's notes, but the one to the slide, under the ids its text names them by. */
const notesRels = (doc: OpenDocument, part: PartName): NewRelationship[] =>
  relationshipsOf(doc, part).flatMap((r): NewRelationship[] => {
    if (/\/slide$/u.test(r.type)) return [];
    if (r.part != null) return [{ id: r.id, type: r.type, part: r.part }];
    return [{ id: r.id, type: r.type, url: r.target }];
  });

/** One page notes go on to: its slide's parts and what reaches them. */
interface Page {
  readonly slide: number;
  readonly edits: readonly PartEdit[];
  readonly registry: readonly PartRegistry[];
  readonly rel: string;
}

/** The box of the notes on a page of their own: the notes box's width, from `top` to `foot`, in EMU. */
export interface OnBox {
  readonly top: Emu;
  readonly foot: Emu;
}

/** Makes each page the notes of `n` go on to; `made` numbers the parts, `ids` the presentation's relationships. */
function pagesOn(
  doc: OpenDocument,
  deck: DeckModel,
  n: NotesText,
  rest: readonly (readonly Para[])[],
  at: { readonly on: OnBox; readonly used: string[]; readonly ids: RelationshipIds },
): Page[] {
  const slide = deck.slides[n.slide];
  if (slide === undefined || n.box === null) return [];
  const box: Box = { ...n.box, y: at.on.top, h: (at.on.foot - at.on.top) as Emu };
  const head = headPara(n, slide);
  const title = head.items[0]?.text ?? "";
  return rest.map((paras, k): Page => {
    const part = nextPartName(doc, "/ppt/slides/", "slide", "xml", at.used);
    const notes = nextPartName(doc, "/ppt/notesSlides/", "notesSlide", "xml", at.used);
    at.used.push(part, notes);
    const rel = at.ids.next(deck.part);
    return {
      slide: n.slide,
      rel,
      edits: [
        { part, text: onSlide(`${title} (${k + 2})`) },
        { part: notes, text: onNotes(n, [head, ...paras], box) },
      ],
      registry: [
        { source: deck.part, fresh: [{ name: part, rel: relType("slide"), type: SLIDE_TYPE, id: rel }] },
        {
          source: part,
          fresh: [{ name: notes, rel: relType("notesSlide"), type: NOTES_TYPE }],
          also: [{ type: relType("slideLayout"), part: slide.layout }],
        },
        {
          source: notes,
          fresh: [],
          also: [...notesRels(doc, n.part), { type: relType("slide"), part }],
        },
      ],
    };
  });
}

/** The presentation part with a slide entry at the end of its list for each page added. */
function listed(doc: OpenDocument, deck: DeckModel, pages: readonly Page[]): PartEdit[] {
  const read = partXml(doc, deck.part);
  const last = deck.slides.at(-1)?.key;
  if (read === undefined || !read.ok || last === undefined || pages.length === 0) return [];
  const t = read.xml.tokens;
  const first = newSlideId(deck);
  const entries = pages.map((p, k) => insertSlideEntry(t, last, (first + k) as SlideKey, p.rel));
  return [{ part: deck.part, text: spliceXml(t.source, entries) }];
}

/** The deck its notes pages are drawn from; `as` names the slides, from 0, whose notes do not fit as they are set. */
export function notesCopy(
  doc: OpenDocument,
  deck: DeckModel,
  notes: readonly NotesText[],
  as: ReadonlyMap<number, NotesAs>,
  on: OnBox,
): NotesCopy {
  const at = { on, used: [] as string[], ids: new RelationshipIds(doc) };
  const pages: Page[] = [];
  const edits: PartEdit[] = notes.map((n) => {
    const how = as.get(n.slide);
    const share = how !== undefined && "share" in how ? how.share : 1;
    const paras = share === 1 ? n.paras : n.paras.map((p) => resized(p, (pt) => pt * share));
    const [under = [], ...rest] = notesPages(paras, how !== undefined && "cuts" in how ? how.cuts : []);
    pages.push(...pagesOn(doc, deck, n, rest, at));
    return { part: n.part, text: spliceXml(n.t.source, textSplices(n, under)) };
  });
  const registry = registryEdits(doc, pages.flatMap((p) => p.registry));
  const all = [...edits, ...pages.flatMap((p) => p.edits), ...listed(doc, deck, pages), ...registry.edits];
  const made = replaceParts(doc, all);
  return made.ok ? { doc: made.doc, added: pages.map((p) => p.slide) } : { doc, added: [] };
}
