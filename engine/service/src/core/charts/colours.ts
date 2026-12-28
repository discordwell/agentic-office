// A chart series' colour: its own solid fill in its c:spPr (a line's in its a:ln), else the colour its c:idx draws
// with. That is the chart's colour style part's list when the part cycles it (cs:colorStyle meth "cycle"), else the
// theme's six accents in order, as c:style 2 (the default) draws them, each later round darker. A chart whose c:style
// is another, or whose colour style does not cycle, draws in colours named "automatic" here.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, relationshipsOf } from "../opc/index.ts";
import { attr, descendants, int, kid } from "../sml/xml.ts";
import { attributesOf, childElements, elementRange, localName, prefixBeside, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { A, CHART } from "./read.ts";
import { shadeAt, shadeMods } from "./shades.ts";

export interface Colour {
  /** The colour element an a:solidFill holds, as the part writes it; null where it is not one solid colour. */
  readonly xml: string | null;
  /** "accent2", "accent1, darker", "C55A11", "automatic", "its own fill". */
  readonly name: string;
  /** In the series' own c:spPr; false: drawn from its c:idx. */
  readonly own: boolean;
}
/**
 * The colour a series with no fill of its own draws with, by its c:idx; null where this does not know it. `cycles`: the
 * chart's own colour style gives it, its shades with it.
 */
export type Palette = (((idx: number) => Colour) & { readonly cycles?: true }) | null;

const FILLS = new Set(["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"]);
/** The plots whose series draw as lines, their colour in a:ln. */
const LINE_PLOTS: ReadonlySet<string> = new Set(["lineChart", "line3DChart", "radarChart"]);
/** Whether a series draws as a line, by the plot it stands in. */
export const drawsLine = (t: XmlTokens, ser: number): boolean => LINE_PLOTS.has(localName(tagName(t, t.parent[ser] ?? 0)));
const AUTOMATIC: Colour = { xml: null, name: "automatic", own: false };

/** The prefix the part binds to a namespace at its root, with its colon, or null. */
export function boundPrefix(t: XmlTokens, uri: string): string | null {
  const a = attributesOf(t, t.root).find((x) => x.name.startsWith("xmlns:") && x.raw === uri);
  return a === undefined ? null : `${a.name.slice("xmlns:".length)}:`;
}

/** DrawingML's prefix in the part, and what a new element named with the prefix `own` declares where the root binds none. */
export function drawingMl(t: XmlTokens, own: string): { readonly a: string; readonly ns: string } {
  const bound = boundPrefix(t, A);
  const a = prefixBeside(own, "a");
  return bound === null ? { a: `${a}:`, ns: ` xmlns:${a}="${A}"` } : { a: bound, ns: "" };
}

const slice = (t: XmlTokens, el: number): string => {
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};

/** A colour element's name: its slot or hex, "darker" or "lighter" when a transform shades it. */
export function colourName(xml: string): string {
  const m = /<(?:\w+:)?(schemeClr|srgbClr|sysClr|prstClr)\s+val="([^"]*)"/u.exec(xml);
  if (m === null) return "its own fill";
  const base = m[1] === "srgbClr" ? (m[2] ?? "").toUpperCase() : (m[2] ?? "");
  const shade = /lumOff|tint/u.test(xml)
    ? ", lighter"
    : /lumMod|shade/u.test(xml)
      ? ", darker"
      : "";
  return `${base}${shade}`;
}

/** Whether a series is a scatter's: a line, markers or both. */
export const scatters = (t: XmlTokens, ser: number): boolean => localName(tagName(t, t.parent[ser] ?? 0)) === "scatterChart";

/** A scatter's colour: its line's, or its markers' where it draws no line; null where it states neither. */
function scatterColour(t: XmlTokens, ser: number): Colour | null {
  const [sp, marker] = [kid(t, ser, "spPr", CHART), kid(t, ser, "marker", CHART)];
  const holders = [sp === undefined ? undefined : kid(t, sp, "ln", A), marker === undefined ? undefined : kid(t, marker, "spPr", CHART)];
  const [clr] = holders.flatMap((h) => {
    const fill = h === undefined ? undefined : kid(t, h, "solidFill", A);
    return fill === undefined ? [] : childElements(t, fill).slice(0, 1);
  });
  if (clr === undefined) return null;
  const xml = slice(t, clr);
  return { xml, name: colourName(xml), own: true };
}

/** The series' own colour, or null when its c:spPr gives it none. */
export function ownColour(t: XmlTokens, ser: number): Colour | null {
  if (scatters(t, ser)) return scatterColour(t, ser);
  const sp = kid(t, ser, "spPr", CHART);
  const holder = sp === undefined ? undefined : drawsLine(t, ser) ? kid(t, sp, "ln", A) : sp;
  const fill =
    holder === undefined
      ? undefined
      : childElements(t, holder).find((k) => FILLS.has(localName(tagName(t, k))));
  if (fill === undefined) return null;
  const clr = childElements(t, fill)[0];
  if (localName(tagName(t, fill)) !== "solidFill" || clr === undefined)
    return { xml: null, name: "its own fill", own: true };
  const xml = slice(t, clr);
  return { xml, name: colourName(xml), own: true };
}

/** The theme's accents by c:idx, as c:style 2 draws them; `a` is the part's DrawingML prefix with its colon. */
export function accents(a: string): NonNullable<Palette> {
  return (idx) => {
    const slot = `accent${(idx % 6) + 1}`;
    const xml =
      idx < 6
        ? `<${a}schemeClr val="${slot}"/>`
        : `<${a}schemeClr val="${slot}"><${a}lumMod val="60000"/></${a}schemeClr>`;
    return { xml, name: colourName(xml), own: false };
  };
}

/** The colours a new series chooses from, the accents and then their shades (shades.ts), in the part's prefix. */
export const shades =
  (a: string): NonNullable<Palette> =>
  (idx) => {
    const s = shadeAt(idx);
    const mods = shadeMods(s, a);
    const xml =
      mods === "" ? `<${a}schemeClr val="accent${s.accent}"/>` : `<${a}schemeClr val="accent${s.accent}">${mods}</${a}schemeClr>`;
    return { xml, name: colourName(xml), own: false };
  };

/** The colour style part's cycle: its colours in turn, each round with the next variation's transforms. */
function cycled(t: XmlTokens, a: string): Palette {
  const kids = childElements(t, t.root);
  const colours = kids.filter((k) => localName(tagName(t, k)).endsWith("Clr"));
  const variations = kids.filter((k) => localName(tagName(t, k)) === "variation");
  if (colours.length === 0) return null;
  const at = (idx: number): Colour => {
    const c = colours[idx % colours.length];
    if (c === undefined) return AUTOMATIC;
    const round = Math.floor(idx / colours.length);
    const v = variations.length === 0 ? undefined : variations[round % variations.length];
    const transforms =
      v === undefined
        ? ""
        : childElements(t, v)
            .map((k) => slice(t, k))
            .join("");
    const local = localName(tagName(t, c));
    const val = attr(t, c, "val") ?? "";
    const own = childElements(t, c)
      .map((k) => slice(t, k))
      .join("");
    const inner = `${own}${transforms}`.replace(/<(\/?)\w+:/gu, `<$1${a}`);
    const xml =
      inner === ""
        ? `<${a}${local} val="${val}"/>`
        : `<${a}${local} val="${val}">${inner}</${a}${local}>`;
    return { xml, name: colourName(xml), own: false };
  };
  return Object.assign(at, { cycles: true as const });
}

/** The palette a chart part's series draw with by c:idx, its colours in the part's own DrawingML prefix. */
export function paletteOf(doc: OpenDocument, part: PartName, t: XmlTokens): Palette {
  const a = boundPrefix(t, A) ?? "a:";
  const style = descendants(t, t.root, "style", CHART)[0];
  const n = style === undefined ? null : int(attr(t, style, "val"));
  if (n !== null && n !== 2) return null;
  const rel = relationshipsOf(doc, part).find((r) => r.type.endsWith("/chartColorStyle"));
  const x = rel?.part == null ? undefined : partXml(doc, rel.part);
  if (x?.ok !== true) return accents(a);
  const cs = x.xml.tokens;
  return attr(cs, cs.root, "meth") === "cycle" ? cycled(cs, a) : null;
}

/** Each series' colour as the chart draws it, in the order of `sers`. */
export function seriesColours(
  t: XmlTokens,
  sers: readonly { readonly el: number; readonly idx: number }[],
  palette: Palette,
): Colour[] {
  return sers.map((s) => ownColour(t, s.el) ?? palette?.(s.idx) ?? AUTOMATIC);
}
