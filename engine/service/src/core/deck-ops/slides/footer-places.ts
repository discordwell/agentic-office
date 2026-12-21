// A layout's footer and number places, and the master's p:hf that turns them on for a new slide. A layout that lacks a
// place its master has gains it as PowerPoint writes one on a layout: the master's type and size, no box of its own, so
// it lies where the master's does, and a level style that states no more than the colour the layout's own ground needs
// (footer-ink.ts). A master gains no place.
import type { HeaderFooter, LayoutModel, MasterModel, PlaceholderModel } from "../../pml/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import { A, attr, kid, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { escapeAttribute, escapeText } from "../../xml/escape.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { placeInk } from "./footer-ink.ts";
import { frontOf } from "./layout-write.ts";
import { SLIDENUM_ID } from "./new-slide.ts";

/** A deck-wide place, the footer's or the slide number's, or the date's, which a save gives one slide at a time. */
export type FootType = "dt" | "ftr" | "sldNum";

/** The idx PowerPoint gives each place on a layout. */
const IDX: Readonly<Record<FootType, number>> = { dt: 10, ftr: 11, sldNum: 12 };
const STEMS: Readonly<Record<FootType, string>> = {
  dt: "Date Placeholder",
  ftr: "Footer Placeholder",
  sldNum: "Slide Number Placeholder",
};

export const placeOf = (
  x: { readonly placeholders: readonly PlaceholderModel[] },
  type: FootType,
): PlaceholderModel | undefined => x.placeholders.find((p) => p.type === type);

/** Whether the part is in the p: and a: prefixes, as the places are written. */
export const plainPrefixes = (t: XmlTokens): boolean =>
  prefixFor(t, P) === "p" && prefixFor(t, A) === "a";

/** The idx the layout's place takes: its sibling layouts', PowerPoint's, or one above every idx it holds. */
function idxFor(master: MasterModel, layout: LayoutModel, type: FootType): number {
  const held = new Set(layout.placeholders.map((p) => p.idx));
  const siblings = master.layouts.flatMap((l) => placeOf(l, type)?.idx ?? []);
  return [...siblings, IDX[type]].find((i) => !held.has(i)) ?? Math.max(...held) + 1;
}

function placeXml(
  x: {
    readonly type: FootType;
    readonly idx: number;
    readonly id: number;
    readonly words: string;
    readonly ink: string | null;
  },
  t: XmlTokens,
  ph: PlaceholderModel,
): string {
  const src = t.source.slice(ph.src.from, ph.src.to);
  const name = /<p:cNvPr\b[^>]*\bname="([^"]*)"/u.exec(src)?.[1]?.replace(/\s*\d+$/u, "") ?? "";
  const size = /<p:ph\b[^>]*\bsz="(\w+)"/u.exec(src)?.[1] ?? "quarter";
  const lang = escapeAttribute(/\slang="([^"]+)"/u.exec(t.source)?.[1] ?? "en-US", '"');
  const fld = /<a:fld\b[^>]*\bid="(\{[^"]+\})"/u.exec(src)?.[1] ?? SLIDENUM_ID;
  const fill = x.ink === null ? "/>" : `><a:solidFill><a:schemeClr val="${x.ink}"/></a:solidFill></a:defRPr>`;
  const run =
    x.type === "sldNum"
      ? `<a:fld id="${fld}" type="slidenum"><a:rPr lang="${lang}"/><a:t>‹#›</a:t></a:fld>`
      : x.words === ""
        ? ""
        : `<a:r><a:rPr lang="${lang}"/><a:t>${escapeText(x.words)}</a:t></a:r>`;
  const stem = name === "" ? STEMS[x.type] : name;
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${x.id}" name="${stem} ${x.id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph type="${x.type}" sz="${size}" idx="${x.idx}"/></p:nvPr></p:nvSpPr><p:spPr/>` +
    `<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr${fill}</a:lvl1pPr></a:lstStyle>` +
    `<a:p>${run}<a:endParaRPr lang="${lang}"/></a:p></p:txBody></p:sp>`
  );
}

/**
 * The places of `types` the layout lacks and its master has, in front of the layout's pieces; null where it lacks
 * none, or is written in other prefixes. `words`: the footer place's.
 */
export function gainedPlaces(
  master: MasterModel,
  layout: LayoutModel,
  tokens: { readonly master: XmlTokens; readonly layout: XmlTokens },
  types: readonly FootType[],
  words: string,
): XmlSplice | null {
  if (!plainPrefixes(tokens.layout) || !plainPrefixes(tokens.master)) return null;
  const top = topShapeId(tokens.layout);
  const xml = types
    .flatMap((type) => {
      const ph = placeOf(master, type);
      return ph === undefined || placeOf(layout, type) !== undefined ? [] : [{ type, ph }];
    })
    .map(({ type, ph }, k) => {
      const ink = placeInk(master, layout, ph, tokens);
      const idx = idxFor(master, layout, type);
      return placeXml({ type, idx, id: top + 1 + k, words, ink }, tokens.master, ph);
    })
    .join("");
  const at = frontOf(tokens.layout);
  return xml === "" ? null : { from: at, to: at, text: xml };
}

const isOff = (raw: string | undefined): boolean => raw === "0" || raw === "false";

/**
 * The master's p:hf with each switch of `to`: set where it is written, made with what the deck's slides show now where
 * the master has none. Empty where it says so already; a master with none and nothing to turn on keeps none.
 */
export function switched(
  t: XmlTokens,
  now: HeaderFooter | null,
  to: Readonly<Partial<Record<FootType, boolean>>>,
): XmlSplice[] {
  const hf = kid(t, t.root, "hf", P);
  const asked = Object.entries(to) as [FootType, boolean][];
  if (hf !== undefined)
    return asked
      .filter(([type, on]) => isOff(attr(t, hf, type)) === on)
      .map(([type, on]) => setAttribute(t, hf, type, on ? "1" : "0"));
  const p = prefixFor(t, P);
  if (p === null || !asked.some(([, on]) => on)) return [];
  const is = { ftr: now?.ftr ?? false, sldNum: now?.sldNum ?? false, ...to };
  const off = [
    ...(is.sldNum ? [] : [' sldNum="0"']),
    ' hdr="0"',
    ...(is.ftr ? [] : [' ftr="0"']),
    ...(now?.dt === true ? [] : [' dt="0"']),
  ];
  // p:hf stands before p:txStyles (pml.xsd CT_SlideMaster).
  const next = kid(t, t.root, "txStyles", P) ?? kid(t, t.root, "extLst", P);
  const at =
    next === undefined ? (t.start[t.pair[t.root] ?? t.root] ?? 0) : elementRange(t, next).from;
  return [{ from: at, to: at, text: `<${p}:hf${off.join("")}/>` }];
}
