// The style chain (ECMA-376 17.7): each style's own properties, basedOn up to the root, the document defaults
// beneath them all, the latent styles, the theme's fonts, and the names a reader sees in the style gallery. A run's
// effective properties are resolve.ts'.
import { attr, child, children, intAttr, wVal, type Named } from "../wml/names.ts";
import { sideMargin } from "../wml/widths.ts";
import { readBorders, type Borders } from "./borders.ts";
import { NO_LATENT, readLatentStyles, type LatentStyles } from "./latent.ts";
import { mergePara, readParaProps, type ParaProps } from "./para.ts";
import { NO_PROPS, readRunProps, type RunProps } from "./props.ts";
import { readStops, stopsOver, type Stop } from "./stops.ts";
import { NO_FONT_LANG, type ThemeFontLang, type ThemeFontScheme } from "./theme.ts";

export interface NumRef {
  readonly numId: number | null;
  readonly ilvl: number | null;
}
/** A table style's own left and right cell margins, in twentieths of a point; a side it does not state is absent. */
export interface CellSides {
  readonly left?: number;
  readonly right?: number;
}
export interface StyleDef {
  readonly id: string;
  readonly type: string;
  readonly name: string | null;
  readonly basedOn: string | null;
  /** w:next: the style of the paragraph Enter makes after this one. */
  readonly next: string | null;
  readonly rPr: RunProps;
  readonly outlineLvl: number | null;
  readonly numPr: NumRef | null;
  /** A table style's conditional run properties, by w:type, such as "firstRow". */
  readonly conditional: ReadonlyMap<string, RunProps>;
  /** Its spacing, keep with next and indent (para.ts). */
  readonly para: ParaProps;
  /** A table style's own borders (borders.ts). */
  readonly borders: Borders;
  readonly sides: CellSides;
  /** Its own tab stops, those that clear one of the style it is based on among them (stops.ts). */
  readonly stops: readonly Stop[];
}
export interface StyleSheet {
  readonly byId: ReadonlyMap<string, StyleDef>;
  readonly defaults: RunProps;
  /** w:pPrDefault's paragraph properties. */
  readonly paraDefaults: ParaProps;
  /** The style marked as the default; where none is, the one named Normal, which Word and LibreOffice then take. */
  readonly defaultParagraph: string | null;
  readonly defaultTable: string | null;
  readonly latent: LatentStyles;
  /** The theme part's fonts, or null when the package has none. */
  readonly theme: ThemeFontScheme | null;
  readonly fontLang: ThemeFontLang;
  /** The theme's colour of a link, six hex digits; absent when the package has no theme that gives one. */
  readonly linkColor?: string;
}

export const EMPTY_SHEET: StyleSheet = {
  byId: new Map(),
  defaults: NO_PROPS,
  paraDefaults: {},
  defaultParagraph: null,
  defaultTable: null,
  latent: NO_LATENT,
  theme: null,
  fontLang: NO_FONT_LANG,
};

/** A w:numPr: its numId and ilvl, each null when absent. */
export function readNumPr(n: Named, numPr: number): NumRef | null {
  if (numPr < 0) return null;
  const id = child(n, numPr, "w:numId");
  const lvl = child(n, numPr, "w:ilvl");
  return {
    numId: id < 0 ? null : intAttr(n, id, "w", "val"),
    ilvl: lvl < 0 ? null : intAttr(n, lvl, "w", "val"),
  };
}

function conditionalOf(n: Named, s: number): Map<string, RunProps> {
  const out = new Map<string, RunProps>();
  for (const c of children(n, s)) {
    if (n.name[c] !== "w:tblStylePr") continue;
    const type = attr(n, c, "w", "type");
    if (type !== undefined && !out.has(type))
      out.set(type, readRunProps(n, child(n, c, "w:rPr")).props);
  }
  return out;
}

function readSides(n: Named, mar: number): CellSides {
  const [left, right] = [sideMargin(n, mar, ["w:left", "w:start"]), sideMargin(n, mar, ["w:right", "w:end"])];
  return { ...(left === null ? {} : { left }), ...(right === null ? {} : { right }) };
}

function readStyle(n: Named, s: number): StyleDef | null {
  const id = attr(n, s, "w", "styleId");
  if (id === undefined) return null;
  const name = child(n, s, "w:name");
  const basedOn = child(n, s, "w:basedOn");
  const next = child(n, s, "w:next");
  const pPr = child(n, s, "w:pPr");
  const outline = pPr < 0 ? -1 : child(n, pPr, "w:outlineLvl");
  return {
    conditional: conditionalOf(n, s),
    id,
    type: attr(n, s, "w", "type") ?? "paragraph",
    name: name < 0 ? null : (wVal(n, name) ?? null),
    basedOn: basedOn < 0 ? null : (wVal(n, basedOn) ?? null),
    next: next < 0 ? null : (wVal(n, next) ?? null),
    rPr: readRunProps(n, child(n, s, "w:rPr")).props,
    outlineLvl: outline < 0 ? null : intAttr(n, outline, "w", "val"),
    numPr: pPr < 0 ? null : readNumPr(n, child(n, pPr, "w:numPr")),
    para: readParaProps(n, pPr),
    borders: readBorders(n, child(n, child(n, s, "w:tblPr"), "w:tblBorders")),
    sides: readSides(n, child(n, child(n, s, "w:tblPr"), "w:tblCellMar")),
    stops: readStops(n, pPr),
  };
}

const NORMAL = "Normal";
const isNormal = (name: string): boolean => name.toLowerCase() === NORMAL.toLowerCase();

/** The styles part, with the theme's fonts and settings' theme font languages the sheet resolves fonts with. */
export function readStyles(
  n: Named | null,
  theme: ThemeFontScheme | null = null,
  fontLang: ThemeFontLang = NO_FONT_LANG,
): StyleSheet {
  if (n === null || n.name[n.t.root] !== "w:styles") return { ...EMPTY_SHEET, theme, fontLang };
  const byId = new Map<string, StyleDef>();
  let defaults = NO_PROPS;
  let paraDefaults: ParaProps = {};
  let defaultParagraph: string | null = null;
  let defaultTable: string | null = null;
  let latent = NO_LATENT;
  for (const c of children(n, n.t.root)) {
    if (n.name[c] === "w:latentStyles") latent = readLatentStyles(n, c);
    if (n.name[c] === "w:docDefaults") {
      const rd = child(n, c, "w:rPrDefault");
      if (rd >= 0) defaults = readRunProps(n, child(n, rd, "w:rPr")).props;
      const pd = child(n, c, "w:pPrDefault");
      if (pd >= 0) paraDefaults = readParaProps(n, child(n, pd, "w:pPr"));
      continue;
    }
    if (n.name[c] !== "w:style") continue;
    const s = readStyle(n, c);
    if (s === null || byId.has(s.id)) continue;
    byId.set(s.id, s);
    const isDefault = attr(n, c, "w", "default");
    if (isDefault === "1" || isDefault === "true") {
      if (s.type === "paragraph") defaultParagraph ??= s.id;
      if (s.type === "table") defaultTable ??= s.id;
    }
  }
  defaultParagraph ??=
    [...byId.values()].find((s) => s.type === "paragraph" && isNormal(s.name ?? s.id))?.id ?? null;
  return { byId, defaults, paraDefaults, defaultParagraph, defaultTable, latent, theme, fontLang };
}

/** The style and its ancestors, the root first. A cycle or a missing parent ends the chain. */
export function styleChain(sheet: StyleSheet, id: string | null): readonly StyleDef[] {
  const out: StyleDef[] = [];
  const seen = new Set<string>();
  for (let at = id; at !== null && !seen.has(at) && out.length < 32;) {
    seen.add(at);
    const s = sheet.byId.get(at);
    if (s === undefined) break;
    out.push(s);
    at = s.basedOn;
  }
  return out.reverse();
}

/** A paragraph style's properties: the document defaults, then its chain from the root (null: the default style). */
export function styleParaProps(sheet: StyleSheet, id: string | null): ParaProps {
  return styleChain(sheet, id ?? sheet.defaultParagraph).reduce(
    (acc, s) => mergePara(acc, s.para),
    sheet.paraDefaults,
  );
}

/** The tab stops a paragraph of style `id` has before its own (null: the default style), from the left. */
export const styleStops = (sheet: StyleSheet, id: string | null): Stop[] =>
  styleChain(sheet, id ?? sheet.defaultParagraph).reduce<Stop[]>(
    (acc, s) => stopsOver(acc, s.stops),
    [],
  );

/**
 * A paragraph style's properties in a table cell, as Word sets them (ECMA-376 17.7.2): the document defaults, then
 * the table's style (`table` null: the default table style), then the paragraph style, each chain from its root.
 */
export function cellParaProps(sheet: StyleSheet, table: string | null, pStyle: string | null): ParaProps {
  const chain = (id: string | null): ParaProps =>
    styleChain(sheet, id).reduce<ParaProps>((acc, s) => mergePara(acc, s.para), {});
  return [chain(table ?? sheet.defaultTable), chain(pStyle ?? sheet.defaultParagraph)].reduce(
    mergePara,
    sheet.paraDefaults,
  );
}

/** The cell margins of table style `id`, or of the default one: each side as the last style of its chain states it. */
export const styleSides = (sheet: StyleSheet, id: string | null): CellSides =>
  Object.assign({}, ...styleChain(sheet, id ?? sheet.defaultTable).map((s) => s.sides));

/** A table style's borders: each side as the last style of its chain that states it. */
export function styleBorders(sheet: StyleSheet, id: string | null): Borders {
  return styleChain(sheet, id ?? sheet.defaultTable).reduce<Borders>(
    (acc, s) => ({ ...acc, ...s.borders }),
    {},
  );
}

/** An outline level as a heading level: 0 to 8 are levels 1 to 9, 9 is body text (0); any other value says nothing. */
const levelOf = (v: number | null): number | null =>
  v === null || v < 0 || v > 9 ? null : v === 9 ? 0 : v + 1;

/**
 * The heading level a paragraph style gives, 1 to 9: the outline level of the nearest style of its chain that states
 * one, where body text (9) is none and stops the chain, as Word's "TOC Heading" on Heading 1 does; else a built-in
 * heading style's level.
 */
export function styleHeadingLevel(sheet: StyleSheet, pStyle: string | null): number | null {
  const chain = styleChain(sheet, pStyle);
  for (let k = chain.length - 1; k >= 0; k--) {
    const lvl = levelOf(chain[k]?.outlineLvl ?? null);
    if (lvl !== null) return lvl === 0 ? null : lvl;
  }
  const own = chain.at(-1);
  const m = /^heading ([1-9])$/i.exec(own?.name ?? "") ?? /^Heading([1-9])$/.exec(pStyle ?? "");
  return m === null ? null : Number(m[1]);
}

/** The heading level, 1 to 9: the paragraph's own outline level, body text (9) included, else its style's. */
export function headingLevel(
  sheet: StyleSheet,
  pStyle: string | null,
  directOutline: number | null,
): number | null {
  const own = levelOf(directOutline);
  if (own !== null) return own === 0 ? null : own;
  return styleHeadingLevel(sheet, pStyle);
}

/**
 * The paragraph style Word gives the paragraph Enter makes after one of style `id`: its w:next, when that names
 * another paragraph style the sheet defines; null when the new paragraph keeps the old one's properties.
 */
export function nextStyle(sheet: StyleSheet, id: string | null): string | null {
  const own = id ?? sheet.defaultParagraph;
  const next = own === null ? null : (sheet.byId.get(own)?.next ?? null);
  if (next === null || next === own) return null;
  return sheet.byId.get(next)?.type === "paragraph" ? next : null;
}

/**
 * The list a paragraph style numbers by, from the nearest style of its chain that names one, and the level from the
 * nearest that names one, which may be a style under that: "Heading 4" at level 3 of the list "Heading 3" is in.
 */
export function styleNumbering(sheet: StyleSheet, pStyle: string | null): NumRef | null {
  const chain = styleChain(sheet, pStyle).flatMap((s) => s.numPr ?? []);
  const at = chain.findLastIndex((num) => num.numId !== null);
  const numId = chain[at]?.numId ?? null;
  return numId === null ? null : { numId, ilvl: chain.slice(at).findLast((num) => num.ilvl !== null)?.ilvl ?? null };
}

// Word stores built-in names in lower case and shows them otherwise (ECMA-376 17.7.4.9 lists the built-ins).
const SHOWN: Readonly<Record<string, string>> = {
  "annotation text": "Comment Text",
  "annotation reference": "Comment Reference",
  "annotation subject": "Comment Subject",
  "table of figures": "Table of Figures",
  "table of authorities": "Table of Authorities",
  "toa heading": "TOA Heading",
};

/** The other names of its own that Word stores in small letters. */
const SMALL =
  /^(?:heading \d|index \d|index heading|caption|header|footer|(?:footnote|endnote) (?:text|reference)|table of (?:figures|authorities)|toa heading|envelope (?:address|return)|line number|page number|macro)$/u;

/** A style's name as Word shows it: its own names in capitals, and the document's as they are written. */
export function shownName(name: string): string {
  const shown = SHOWN[name];
  if (shown !== undefined) return shown;
  if (/^toc \d$/.test(name)) return name.toUpperCase();
  if (!SMALL.test(name)) return name;
  return name.replace(/(^|\s)(\p{Ll})/gu, (_, space: string, c: string) => space + c.toUpperCase());
}

/** The name a reader sees for a style id, or the id itself when the sheet does not name it. */
export function displayName(sheet: StyleSheet, id: string | null, fallback: string): string {
  if (id === null) return fallback;
  const name = sheet.byId.get(id)?.name ?? null;
  return name === null || name === "" ? id : shownName(name);
}

/** The name of the paragraph style a paragraph has: its own, or the default paragraph style. */
export function paragraphStyleName(sheet: StyleSheet, id: string | null): string {
  return displayName(sheet, id ?? sheet.defaultParagraph, "Normal");
}

/** The id of the paragraph style a paragraph has: its own, else the default one, else the Normal the file leaves out. */
export const paragraphStyleId = (sheet: StyleSheet, id: string | null): string =>
  id ?? sheet.defaultParagraph ?? NORMAL;

/**
 * The w:style of the Normal a styles part leaves out, as other programs write files; null where the part has a default
 * paragraph style, or `id` is another style. Its look is the document's defaults, which its lines have without it.
 */
export function normalLeftOut(sheet: StyleSheet, id: string): string | null {
  if (id !== NORMAL || sheet.defaultParagraph !== null || sheet.byId.has(id)) return null;
  return `<w:style w:type="paragraph" w:default="1" w:styleId="${NORMAL}"><w:name w:val="${NORMAL}"/><w:qFormat/></w:style>`;
}

/** The name of a table's style: its own, or the default table style. */
export function tableStyleName(sheet: StyleSheet, id: string | null): string {
  return displayName(sheet, id ?? sheet.defaultTable, "Normal Table");
}
