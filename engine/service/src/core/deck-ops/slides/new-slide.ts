// A new slide's part from its layout: one placeholder for each of the layout's, empty, with no box of its own, so it
// takes the layout's place, as PowerPoint adds them (inferred); a placeholder whose place the deck's slides of that
// layout keep as a habit away from the layout's box takes the habit's box; the date, footer and slide-number
// placeholders a neighbour of the same layout carries, copied as it carries them, or with no such neighbour the footer
// and slide number its master's p:hf turns on, made from the layout's; and p:clrMapOvr with a:masterClrMapping. Names
// follow the layout's with the number PowerPoint gives, one below the id (inferred from saved decks). Text goes in
// afterwards through core/deck-write, so it takes its class's look.
import type { Box } from "@agentic-office/types";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import type { LayoutModel, PieceModel, PlaceholderModel } from "../../pml/index.ts";
import { A, attr, descendants, kid, P } from "../../pml/xml.ts";
import { attributesOf, elementRange } from "../../xml/access.ts";
import { escapeAttribute, escapeText } from "../../xml/escape.ts";
import { spliceXml } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { Recolour } from "./foot-colour.ts";

export const SLIDE_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
};
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const CREATION_URI = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}";
/** Placeholders PowerPoint adds to a new slide only where the deck's slides carry them. */
export const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum", "hdr"]);
/** Placeholders that hold text, which get an empty text body. */
const TEXT: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle", "body", "obj"]);

const HEAD =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

/** The words a new slide's own date and footer hold, by placeholder type. */
export interface FootWords {
  readonly dt?: string;
  readonly ftr?: string;
}

export interface NewSlideInput {
  /** The layout's part tokens, for its placeholders' names and p:ph attributes. */
  readonly layoutTokens: XmlTokens;
  readonly layout: LayoutModel;
  readonly lang: string;
  /** A habit's box for a placeholder, else null. */
  readonly habit: (ph: PlaceholderModel) => Box | null;
  /** The footer placeholders to carry: each piece with its slide part's tokens. */
  readonly carried: readonly { readonly piece: PieceModel; readonly t: XmlTokens; readonly colour: Recolour | null }[];
  /** The words of the carried date and footer, where they are not the neighbour's. */
  readonly words?: FootWords;
  /** The layout's footer and slide-number placeholders to make when no neighbour carries them, and the slide's number. */
  readonly made: readonly PlaceholderModel[];
  /** Their places on the layout's master, whose look each takes where the layout states none. */
  readonly from?: (ph: PlaceholderModel) => PlaceFrom | null;
  /** A made footer's words, where they are not the layout's. */
  readonly footer?: string | null;
  readonly number: number;
  readonly creationId: number | null;
}

/** The layout placeholder's p:cNvPr name and its p:ph attributes as written, hasCustomPrompt left out. */
function layoutParts(t: XmlTokens, ph: PlaceholderModel): { name: string; ph: string } {
  const nv = kid(t, ph.src.token, "nvSpPr", P) ?? kid(t, ph.src.token, "nvGraphicFramePr", P);
  const c = nv === undefined ? undefined : kid(t, nv, "cNvPr", P);
  const nvPr = nv === undefined ? undefined : kid(t, nv, "nvPr", P);
  const el = nvPr === undefined ? undefined : kid(t, nvPr, "ph", P);
  const name =
    c === undefined ? "" : (attributesOf(t, c).find((a) => a.name === "name")?.raw ?? "");
  const attrs =
    el === undefined ? [] : attributesOf(t, el).filter((a) => a.name !== "hasCustomPrompt");
  return { name, ph: attrs.map((a) => ` ${a.name}="${a.raw}"`).join("") };
}

const spPr = (b: Box | null): string =>
  b === null
    ? "<p:spPr/>"
    : `<p:spPr><a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.w}" cy="${b.h}"/></a:xfrm></p:spPr>`;

/** An empty placeholder of the slide for the layout's placeholder `ph`, with shape id `id`. */
export function placeholderXml(
  i: Pick<NewSlideInput, "layoutTokens" | "lang" | "habit">,
  ph: PlaceholderModel,
  id: number,
): string {
  const own = layoutParts(i.layoutTokens, ph);
  const stem = own.name.replace(/\s*\d+$/u, "");
  const name = escapeAttribute(`${stem === "" ? "Placeholder" : stem} ${id - 1}`, '"');
  const body = TEXT.has(ph.type)
    ? `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="${escapeAttribute(i.lang, '"')}" dirty="0"/></a:p></p:txBody>`
    : "";
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph${own.ph}/></p:nvPr></p:nvSpPr>${spPr(i.habit(ph))}${body}</p:sp>`
  );
}

/** A carried placeholder's paragraphs as one of `words`, with the first one's own look and its first run's. */
function wordsIn(c: NewSlideInput["carried"][number], words: string): Parameters<typeof spliceXml>[1] {
  const { t, piece } = c;
  const ps = descendants(t, piece.src.token, "p", A).map((i) => ({ i, ...elementRange(t, i) }));
  const [first, last] = [ps[0], ps.at(-1)];
  if (first === undefined || last === undefined) return [];
  const text = (i: number | undefined): string => {
    const r = i === undefined ? null : elementRange(t, i);
    return r === null ? "" : t.source.slice(r.from, r.to);
  };
  const run = kid(t, first.i, "r", A) ?? kid(t, first.i, "fld", A);
  const rPr = run === undefined ? "" : text(kid(t, run, "rPr", A));
  const pPr = text(kid(t, first.i, "pPr", A));
  const para = `<a:p>${pPr}<a:r>${rPr}<a:t>${escapeText(words)}</a:t></a:r></a:p>`;
  return [{ from: first.from, to: last.to, text: para }];
}

/**
 * A carried footer placeholder's own XML with its p:cNvPr id set to `id`, each slidenum field's text the new slide's
 * `number`, not the number of the slide it was carried from (a carried piece is in the a: prefix), its colour the new
 * layout's where it had its own layout's (foot-colour.ts), and a date's
 * or footer's words those of `words`, where given.
 */
function carriedXml(
  c: NewSlideInput["carried"][number],
  id: number,
  { number, words = {} }: Pick<NewSlideInput, "number" | "words">,
): string {
  const { t, piece } = c;
  const r = elementRange(t, piece.src.token);
  const nv = kid(t, piece.src.token, "nvSpPr", P);
  const cNvPr = nv === undefined ? undefined : kid(t, nv, "cNvPr", P);
  const ids = cNvPr === undefined ? [] : [setAttribute(t, cNvPr, "id", String(id))];
  const numbers = descendants(t, piece.src.token, "fld", A)
    .filter((f) => attr(t, f, "type") === "slidenum")
    .flatMap((f) => descendants(t, f, "t", A))
    .map((x) => ({ ...elementRange(t, x), text: `<a:t>${number}</a:t>` }));
  const type = piece.placeholder?.type;
  const own = type === "dt" || type === "ftr" ? words[type] : undefined;
  const xml = spliceXml(t.source.slice(0, r.to), [...ids, ...(own === undefined ? numbers : wordsIn(c, own))]);
  return c.colour === null ? xml.slice(r.from) : xml.slice(r.from).replaceAll(c.colour.was, c.colour.now);
}

/** A slidenum field's id when the layout's gives none: any GUID serves, PowerPoint writes its own. */
export const SLIDENUM_ID = "{2B7E4D1A-6C3F-4E9B-8A52-1F0D9C3E7B44}";

/** The first level's look a placeholder's own list style states: its alignment, its run's attributes and children. */
interface FirstLevel {
  readonly algn: string | undefined;
  readonly attrs: ReadonlyMap<string, string>;
  readonly fill: string;
}

export function firstLevel(t: XmlTokens, ph: PlaceholderModel): FirstLevel {
  const lvl = /<a:lvl1pPr\b([^>]*)>([\s\S]*?)<\/a:lvl1pPr>/u.exec(t.source.slice(ph.src.from, ph.src.to));
  const def = /<a:defRPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:defRPr>)/u.exec(lvl?.[2] ?? "");
  const attrs = [...(def?.[1] ?? "").matchAll(/\s([\w:]+)="([^"]*)"/gu)]
    .map((m) => [m[1] ?? "", m[2] ?? ""] as const)
    .filter(([name]) => name !== "kern" && name !== "lang");
  return {
    algn: /\balgn="(\w+)"/u.exec(lvl?.[1] ?? "")?.[1],
    attrs: new Map(attrs),
    fill: def?.[2] ?? "",
  };
}

/** The master's place a layout's takes what it does not state from, with its part's tokens. */
export interface PlaceFrom {
  readonly t: XmlTokens;
  readonly ph: PlaceholderModel;
}

/**
 * A footer or slide-number placeholder made from its layout's, in the a: and p: prefixes: `words` (escaped), else the
 * layout's footer text, or the slidenum field, with the layout's first-level look, then its master's, written on the
 * run and its alignment on the paragraph. LibreOffice draws a slide's footer text in its own serif, centred, when the
 * look is only inherited. Null for a footer with no text.
 */
export function madeXml(
  i: Pick<NewSlideInput, "layoutTokens" | "lang" | "number">,
  ph: PlaceholderModel,
  id: number,
  words: string | null = null,
  from: PlaceFrom | null = null,
): string | null {
  const src = i.layoutTokens.source.slice(ph.src.from, ph.src.to);
  const level = firstLevel(i.layoutTokens, ph);
  const its = from === null ? level : firstLevel(from.t, from.ph);
  const algn = level.algn ?? its.algn;
  const attrs = [...new Map([...its.attrs, ...level.attrs])].map(([k, v]) => ` ${k}="${v}"`).join("");
  const fill = level.fill === "" ? its.fill : level.fill;
  const lang = escapeAttribute(i.lang, '"');
  const rPr = `<a:rPr lang="${lang}"${attrs}${fill === "" ? "/>" : `>${fill}</a:rPr>`}`;
  const pPr = algn === undefined ? "" : `<a:pPr algn="${algn}"/>`;
  const text = words ?? [...src.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "").join("");
  const fld = /<a:fld\b[^>]*\bid="(\{[^"]+\})"/u.exec(src)?.[1] ?? SLIDENUM_ID;
  const para =
    ph.type === "sldNum"
      ? `<a:p>${pPr}<a:fld id="${fld}" type="slidenum">${rPr}<a:t>${i.number}</a:t></a:fld></a:p>`
      : text === ""
        ? null
        : `<a:p>${pPr}<a:r>${rPr}<a:t>${text}</a:t></a:r></a:p>`;
  if (para === null) return null;
  const own = layoutParts(i.layoutTokens, ph);
  const stem = own.name.replace(/\s*\d+$/u, "");
  const name = escapeAttribute(`${stem === "" ? "Placeholder" : stem} ${id - 1}`, '"');
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph${own.ph}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${para}</p:txBody></p:sp>`
  );
}

export function newSlideXml(i: NewSlideInput): string {
  let id = 2;
  const pieces: string[] = [];
  for (const ph of i.layout.placeholders)
    if (!FOOTERS.has(ph.type)) pieces.push(placeholderXml(i, ph, id++));
  for (const c of i.carried) pieces.push(carriedXml(c, id++, i));
  for (const ph of i.made) {
    const words = ph.type === "ftr" && typeof i.footer === "string" ? escapeText(i.footer) : null;
    const xml = madeXml(i, ph, id, words, i.from?.(ph) ?? null);
    if (xml !== null) {
      pieces.push(xml);
      id++;
    }
  }
  const ext =
    i.creationId === null
      ? ""
      : `<p:extLst><p:ext uri="${CREATION_URI}"><p14:creationId xmlns:p14="${NS.p14}" val="${i.creationId}"/></p:ext></p:extLst>`;
  return (
    `${DECL}<p:sld xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree>${HEAD}` +
    `${pieces.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${ext}</p:sld>`
  );
}

/** The new slide's relationships part: its layout, as rId1. */
export function newSlideRels(layoutTarget: string): string {
  return (
    `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="${escapeAttribute(layoutTarget, '"')}"/>` +
    "</Relationships>"
  );
}
