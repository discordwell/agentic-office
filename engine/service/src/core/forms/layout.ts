// A form made into a layout of the new deck: what its slide and that slide's layout draw stands on it as it was drawn, a
// shape that covers the slide as its background, and the slide's title, texts, pictures and the room of its tables,
// charts or repeated units are places, each in the look and at the place the slide has them, with a prompt for words.
import type { Box, PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { relType } from "../deck-write/parts.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { XML_DECLARATION } from "../opc/index.ts";
import { layoutOf, type DeckModel, type PieceModel } from "../pml/index.ts";
import { A, kid, P, R } from "../pml/xml.ts";
import { attributesOf, elementRange } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { Carrier } from "./carry.ts";
import type { Form } from "./forms.ts";
import { bodyXml, listStyle } from "./look.ts";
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
  /** The piece whose geometry, fill and line the place has. */
  readonly like: Seen | null;
  readonly body: string;
  readonly list: string;
  readonly text: string;
  /** Its shape is drawn under it, for a program that draws no place in a shape of its layout's but a plain box. */
  readonly over?: boolean;
}

const spPrOf = (t: XmlTokens, p: PieceModel): { readonly look: string; readonly style: string } => {
  const src = t.source.slice(p.src.from, p.src.to);
  const own = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/u.exec(src)?.[1] ?? "";
  return {
    look: own.replace(/<a:xfrm\b[^>]*?(?:\/>|>[\s\S]*?<\/a:xfrm>)/u, ""),
    style: /<p:style>[\s\S]*?<\/p:style>/u.exec(src)?.[0] ?? "",
  };
};

function placeXml(c: Carrier, t: XmlTokens, from: PartName, x: Place): string {
  const id = c.next();
  const { look, style } = x.like === null || x.over === true ? { look: "", style: "" } : spPrOf(t, x.like.piece);
  const p = x.like?.piece;
  const turned = p === undefined ? "" : `${p.rotation === 0 ? "" : ` rot="${Math.round(p.rotation * 60_000)}"`}`;
  const { box: b } = x;
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeAttribute(x.name)} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph ${x.ph}/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm${turned}><a:off x="${Math.round(b.x)}" y="${Math.round(b.y)}"/><a:ext cx="${Math.round(b.w)}" cy="${Math.round(b.h)}"/></a:xfrm>` +
    `${look === "" ? '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' : c.carry(from, look)}</p:spPr>${style}` +
    `<p:txBody>${x.body}${x.list}${x.text}</p:txBody></p:sp>`
  );
}

/** The piece's shape with no words in it, as it stands behind its place. */
const shapeOf = (c: Carrier, t: XmlTokens, from: PartName, s: Seen): string =>
  c.carry(from, t.source.slice(s.piece.src.from, s.piece.src.to)).replace(/(<p:txBody>[\s\S]*?)<a:p>[\s\S]*<\/a:p>/u, `$1${NO_WORDS}`);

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
    const { piece } = s;
    const over = typeof piece.fill === "object" && piece.placeholder === null && piece.geometry !== null && piece.geometry !== "rect";
    out.set(s.at, { ph, name, box, like: s, body: bodyXml(deck, s, "a:", anchor), list: listStyle(deck, t, s, "a:", levels), text: prompt(said), over });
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
  for (const s of r.pictures) out.set(s.at, { ...frame, ph: `type="pic" idx="${++idx}"`, name: "Picture Placeholder", box: s.box, like: s, text: NO_WORDS });
  for (const [type, s] of Object.entries(r.foot) as ["dt" | "ftr" | "sldNum", Seen][])
    out.set(s.at, { ...FEET[type], box: s.box, like: s, body: bodyXml(deck, s, "a:"), list: listStyle(deck, t, s, "a:", 1) });
  return out;
}

const SMALL = '<a:lstStyle><a:lvl1pPr algn="ALIGN"><a:defRPr sz="1000"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>';

/** The footer's and the number's places of a slide that shows neither, for a new deck that has them. */
function addedFeet(x: FormContext, f: Form, t: XmlTokens, c: Carrier): string {
  const r = f.read;
  if (isCover(f) || r.foot.ftr !== undefined || r.foot.sldNum !== undefined) return "";
  const at = footPlaces(x.deck, r);
  const one = (type: "ftr" | "sldNum", align: string): string =>
    placeXml(c, t, r.slide.part, { ...FEET[type], box: at[type], like: null, body: '<a:bodyPr lIns="91440" rIns="91440" anchor="ctr"/>', list: SMALL.replace("ALIGN", align) });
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

function groundOf(x: FormContext, f: Form, t: XmlTokens, c: Carrier): string {
  const { slide, ground } = f.read;
  if (ground !== null && ground.piece.picture === null) {
    const fill = /<a:(solidFill|gradFill|pattFill|blipFill)\b[\s\S]*?<\/a:\1>/u.exec(spPrOf(t, ground.piece).look)?.[0];
    if (fill !== undefined) return `<p:bg><p:bgPr>${c.carry(slide.part, fill)}<a:effectLst/></p:bgPr></p:bg>`;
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
  const bg = groundOf(x, f, t, c);
  const own = layoutsOwn(x, f, c);
  const items = slide.pieces.map((p, at) => {
    const place = places.get(at);
    if (place !== undefined) return `${place.over === true && place.like !== null ? shapeOf(c, t, slide.part, place.like) : ""}${placeXml(c, t, slide.part, place)}`;
    return kept.has(at) ? c.carry(slide.part, t.source.slice(p.src.from, p.src.to)) : "";
  });
  const plainMaster = !slide.showMasterShapes || layout?.showMasterShapes === false;
  const type = f.name === "Title slide" ? ' type="title"' : f.name.startsWith("Divider") ? ' type="secHead"' : "";
  const map = kid(t, t.root, "clrMapOvr", P);
  const range = map === undefined || slide.clrMapOvr === null ? null : elementRange(t, map);
  const colours = range === null ? "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>" : t.source.slice(range.from, range.to);
  plan.add(
    part,
    `${XML_DECLARATION}<p:sldLayout ${rootOf(under === null ? [t] : [t, under])}${plainMaster ? ' showMasterSp="0"' : ""}${type} preserve="1" userDrawn="1">` +
      `<p:cSld name="${escapeAttribute(f.name)}">${x.inTheme(bg)}<p:spTree>${EMPTY_TREE}${own}${x.inTheme(items.join(""))}${addedFeet(x, f, t, c)}</p:spTree></p:cSld>${colours}</p:sldLayout>`,
    LAYOUT,
  );
  plan.relate(part, relType("slideMaster"), { part: slide.master });
  return true;
}
