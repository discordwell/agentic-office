// A form made into a layout of the new deck: what its slide and that slide's layout draw stands on it as it was drawn, a
// shape that covers the slide as its background, and the slide's title, texts, pictures and the room of its tables,
// charts or repeated units are places, each in the look and at the place the slide has them, with a prompt for words.
import type { Box, PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { relType } from "../deck-write/parts.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { XML_DECLARATION } from "../opc/index.ts";
import { layoutOf, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";
import { A, kid, P, R } from "../pml/xml.ts";
import { attributesOf, elementRange } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { Carrier } from "./carry.ts";
import type { Form } from "./forms.ts";
import { bodyXml, listStyle } from "./look.ts";
import { placeLook, type PlaceLook } from "./place-look.ts";
import { footPlaces, roomOn, titleRoom } from "./room.ts";
import { holds, IN, isFigure, type Seen } from "./seen.ts";

const LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";
const EMPTY_TREE =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const FIELD = '<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>';
const prompt = (words: string): string => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${words}</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>`;
const NO_WORDS = '<a:p><a:endParaRPr lang="en-US"/></a:p>';

/** Whether the part is written in the prefixes a new layout is. */
export const plainPart = (t: XmlTokens): boolean =>
  prefixFor(t, P) === "p" && prefixFor(t, A) === "a" && ["r", null].includes(prefixFor(t, R));

interface Place {
  /** p:ph's attributes. */
  readonly ph: string;
  readonly name: string;
  readonly box: Box;
  /** The piece the place stands for, turned as it is. */
  readonly like: Seen | null;
  /** The geometry, fill and line it has. */
  readonly look?: PlaceLook;
  /** Its shape, where that is no plain box, is drawn under it: a program may draw a place in such a shape as a plain box, or with its prompt on every slide. */
  readonly over?: boolean;
  readonly body: string;
  readonly list: string;
  readonly text: string;
}

const xfrmXml = (b: Box, p: PieceModel | undefined, flips = ""): string =>
  `<a:xfrm${p === undefined || p.rotation === 0 ? "" : ` rot="${Math.round(p.rotation * 60_000)}"`}${flips}><a:off x="${Math.round(b.x)}" y="${Math.round(b.y)}"/><a:ext cx="${Math.round(b.w)}" cy="${Math.round(b.h)}"/></a:xfrm>`;
const RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

function placeXml(c: Carrier, x: Place): string {
  const { look } = x;
  const p = x.like?.piece;
  const over = x.over === true && look?.plain === false;
  const drawn = over && !look.draws ? "" : (look?.parts ?? []).map((d) => c.carry(d.part, d.xml)).join("");
  const under =
    !over || drawn === "" ? "" :
    `<p:sp><p:nvSpPr><p:cNvPr id="${c.next()}" name="${escapeAttribute(p?.name ?? x.name)}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>` +
    `<p:spPr>${xfrmXml(p?.box ?? x.box, p, `${p?.flipH === true ? ' flipH="1"' : ""}${p?.flipV === true ? ' flipV="1"' : ""}`)}${drawn}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${NO_WORDS}</p:txBody></p:sp>`;
  const id = c.next();
  return (
    under +
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeAttribute(x.name)} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph ${x.ph}/></p:nvPr></p:nvSpPr><p:spPr>${xfrmXml(x.box, p)}${over ? RECT : `${/^<a:(?:prst|cust)Geom\b/u.test(drawn) ? "" : RECT}${drawn}`}</p:spPr>` +
    `<p:txBody>${x.body}${x.list}${x.text}</p:txBody></p:sp>`
  );
}

const FEET = {
  dt: { ph: 'type="dt" sz="half" idx="10"', name: "Date Placeholder", text: NO_WORDS },
  ftr: { ph: 'type="ftr" sz="quarter" idx="11"', name: "Footer Placeholder", text: NO_WORDS },
  sldNum: { ph: 'type="sldNum" sz="quarter" idx="12"', name: "Slide Number Placeholder", text: FIELD },
} as const;

export interface FormContext {
  readonly plan: PartPlan;
  readonly deck: DeckModel;
  /** The list style of the words most slides show, for a place whose slide has a table, a chart or units there. */
  readonly usual: string;
  /** Markup with the colours and faces the new theme holds said by their names. */
  readonly inTheme: (xml: string) => string;
}

/** A form that stands alone and shows no footer: it takes none, as a title slide, and its title is a centred title's. */
const isCover = (f: Form): boolean =>
  /^(?:Title slide|Divider|Closing|Statement)/u.test(f.name) && f.read.foot.ftr === undefined && f.read.foot.sldNum === undefined;

/** The places of the form, by the slide's piece each stands for, in the order of the slide's pieces. */
function placesOf(x: FormContext, f: Form, t: XmlTokens): Map<number, Place> {
  const { deck } = x;
  const r = f.read;
  const room = roomOn(deck, r);
  const out = new Map<number, Place>();
  let idx = 12;
  const words = (s: Seen, kind: "title" | "line" | "text", ph: string, name: string, said: string, levels: number): void => {
    const { box, anchor }: ReturnType<typeof titleRoom> = kind === "title" && !r.usual ? titleRoom(deck, r, s, room.boxOf(s, kind)) : { box: room.boxOf(s, kind) };
    out.set(s.at, { ph, name, box, like: s, look: placeLook(x.plan, deck, s), over: true, body: bodyXml(deck, s, "a:", anchor), list: listStyle(deck, t, s, "a:", levels), text: prompt(said) });
  };
  const cover = isCover(f);
  if (r.title !== null) words(r.title, "title", cover ? 'type="ctrTitle"' : 'type="title"', "Title", "Click to edit Master title style", 1);
  if (r.subtitle !== null) words(r.subtitle, "line", `type="subTitle" idx="${++idx}"`, "Subtitle", "Click to edit Master subtitle style", 1);
  for (const s of r.texts) {
    const main = s.box.h > 1.2 * IN || (s.look?.paragraphs ?? 0) > 2;
    words(s, main ? "text" : "line", main ? `idx="${++idx}"` : `type="body" sz="quarter" idx="${++idx}"`, main ? "Content Placeholder" : "Text Placeholder", isFigure(s) ? "00" : "Click to edit Master text styles", 3);
  }
  const frame = { like: null, body: "<a:bodyPr><a:normAutofit/></a:bodyPr>", list: x.usual, text: prompt("Click to edit Master text styles") };
  for (const s of [...r.tables, ...r.charts]) out.set(s.at, { ...frame, ph: `idx="${++idx}"`, name: "Content Placeholder", box: room.boxOf(s, "frame") });
  if (r.units !== null) {
    const at = Math.min(...r.units.units.flat().map((s) => s.at));
    out.set(at, { ...frame, ph: `idx="${++idx}"`, name: "Content Placeholder", box: r.units.box });
  }
  if (r.drawing !== null) out.set(r.drawing.at, { ...frame, ph: `idx="${++idx}"`, name: "Content Placeholder", box: r.drawing.box });
  for (const s of r.pictures) out.set(s.at, { ...frame, ph: `type="pic" idx="${++idx}"`, name: "Picture Placeholder", box: s.box, like: s, look: placeLook(x.plan, deck, s), text: NO_WORDS });
  for (const [type, s] of Object.entries(r.foot) as ["dt" | "ftr" | "sldNum", Seen][])
    out.set(s.at, { ...FEET[type], box: s.box, like: s, look: placeLook(x.plan, deck, s), body: bodyXml(deck, s, "a:"), list: listStyle(deck, t, s, "a:", 1) });
  return out;
}

const SMALL = '<a:lstStyle><a:lvl1pPr algn="ALIGN"><a:defRPr sz="1000"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>';

/** The footer's and the number's places of a slide that shows neither, for a new deck that has them. */
function addedFeet(x: FormContext, f: Form, c: Carrier): string {
  const r = f.read;
  if (isCover(f) || r.foot.ftr !== undefined || r.foot.sldNum !== undefined) return "";
  const at = footPlaces(x.deck, r);
  const one = (type: "ftr" | "sldNum", align: string): string =>
    placeXml(c, { ...FEET[type], box: at[type], like: null, body: '<a:bodyPr lIns="91440" rIns="91440" anchor="ctr"/>', list: SMALL.replace("ALIGN", align) });
  return `${one("ftr", "l")}${one("sldNum", "r")}`;
}

/** What the slide's layout draws itself, but for its places, where the slide shows it. */
function layoutsOwn(x: FormContext, f: Form, c: Carrier): string {
  const layout = layoutOf(x.deck, f.read.slide);
  if (layout === null || layout === undefined || !f.read.slide.showMasterShapes) return "";
  const t = x.plan.tokens(layout.part);
  return layout.shapes.map((p) => c.carry(layout.part, t.source.slice(p.src.from, p.src.to))).join("");
}

const lightWords = (f: Form): boolean => {
  const rgb = f.read.title?.look?.rgb ?? "000000";
  return [0, 2, 4].reduce((n, k) => n + Number.parseInt(rgb.slice(k, k + 2), 16), 0) > 480;
};
/** Whether the title lies on a panel its slide draws, in words darker than it. */
const onPanel = (f: Form): boolean => !lightWords(f) && f.read.kept.some((k) => typeof k.piece.fill === "object" && f.read.title !== null && holds(k.box, f.read.title.box));

function groundOf(x: FormContext, f: Form, c: Carrier): string {
  const { slide, ground } = f.read;
  if (ground !== null && ground.piece.picture === null) {
    const fill = placeLook(x.plan, x.deck, ground).parts.find((p) => /^<a:(?:solid|grad|patt|blip)Fill/u.test(p.xml));
    if (fill !== undefined) return `<p:bg><p:bgPr>${c.carry(fill.part, fill.xml)}<a:effectLst/></p:bgPr></p:bg>`;
  }
  // A picture over the whole slide is of its subject: its words, or the light panel they lie on, keep a ground they show on.
  if (ground !== null) return `<p:bg><p:bgPr><a:solidFill><a:schemeClr val="${onPanel(f) || lightWords(f) ? "tx2" : "bg2"}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
  const layout = layoutOf(x.deck, slide);
  for (const part of [slide.part, ...(layout == null ? [] : [layout.part])]) {
    const own = x.plan.tokens(part);
    const tree = kid(own, own.root, "cSld", P);
    const bg = tree === undefined ? undefined : kid(own, tree, "bg", P);
    if (bg === undefined) continue;
    const { from, to } = elementRange(own, bg);
    return c.carry(part, own.source.slice(from, to));
  }
  return "";
}

/** The namespaces of the parts a layout's markup comes from, and those a reader may skip. */
function rootOf(parts: readonly XmlTokens[]): string {
  const names = new Map<string, string>([["xmlns:a", A], ["xmlns:r", R], ["xmlns:p", P]]);
  const skip = new Set<string>();
  for (const t of parts)
    for (const a of attributesOf(t, t.root)) {
      if (a.name.startsWith("xmlns:") && !names.has(a.name)) names.set(a.name, a.raw);
      if (a.name === "mc:Ignorable") for (const n of a.raw.split(/\s+/u)) if (n !== "") skip.add(n);
    }
  const ignorable = skip.size === 0 ? "" : ` mc:Ignorable="${[...skip].join(" ")}"`;
  return `${[...names].map(([n, v]) => `${n}="${v}"`).join(" ")}${ignorable}`;
}

/** The colour map the slide shows its colours by: its own, else its layout's, which the new layout would lose; else the master's. */
function mapOf(deck: DeckModel, slide: SlideModel, t: XmlTokens, under: XmlTokens | null): string {
  const from = slide.clrMapOvr !== null ? t : layoutOf(deck, slide)?.clrMapOvr != null ? under : null;
  const el = from === null ? undefined : kid(from, from.root, "clrMapOvr", P);
  if (from === null || el === undefined) return "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";
  const range = elementRange(from, el);
  return from.source.slice(range.from, range.to);
}

/** Adds the form's layout to the package under `part`; false where its slide is written in a way it cannot be made of. */
export function writeLayout(x: FormContext, f: Form, part: PartName): boolean {
  const { plan, deck } = x;
  const { slide } = f.read;
  const layout = layoutOf(deck, slide);
  const t = plan.tokens(slide.part);
  const under = layout == null ? null : plan.tokens(layout.part);
  if (!plainPart(t) || (under !== null && !plainPart(under))) return false;
  const c = new Carrier(plan, part);
  const places = placesOf(x, f, t);
  const kept = new Map(f.read.kept.map((s) => [s.at, s] as const));
  const bg = groundOf(x, f, c);
  const own = layoutsOwn(x, f, c);
  const items = slide.pieces.map((p, at) => {
    const place = places.get(at);
    if (place !== undefined) return placeXml(c, place);
    return kept.has(at) ? c.carry(slide.part, t.source.slice(p.src.from, p.src.to)) : "";
  });
  const plainMaster = !slide.showMasterShapes || layout?.showMasterShapes === false;
  const type = f.name === "Title slide" ? ' type="title"' : f.name.startsWith("Divider") ? ' type="secHead"' : "";
  plan.add(
    part,
    `${XML_DECLARATION}<p:sldLayout ${rootOf(under === null ? [t] : [t, under])}${plainMaster ? ' showMasterSp="0"' : ""}${type} preserve="1" userDrawn="1">` +
      `<p:cSld name="${escapeAttribute(f.name)}">${x.inTheme(bg)}<p:spTree>${EMPTY_TREE}${own}${x.inTheme(items.join(""))}${addedFeet(x, f, c)}</p:spTree></p:cSld>${mapOf(x.deck, slide, t, under)}</p:sldLayout>`,
    LAYOUT,
  );
  plan.relate(part, relType("slideMaster"), { part: slide.master });
  return true;
}
