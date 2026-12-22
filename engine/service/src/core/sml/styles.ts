// xl/styles.xml (ECMA-376 Part 1): number formats, fonts, fills, borders, cellXfs with their alignment and
// protection, and the named cell styles. classes.ts groups the entries into classes.
import type { BorderSide } from "@agentic-office/types";
import { attributesOf, childElements, elementRange } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { colorOf, type Palette } from "./colors.ts";
import type { AlignFacts, BorderFacts, FontFacts } from "./model.ts";
import { formatCode } from "./numfmt-builtin.ts";
import { attr, bool, int, kid, kids, num } from "./xml.ts";

/** One cellXfs entry as read, before grouping. */
export interface XfFacts {
  readonly numFmtId: number;
  readonly code: string;
  readonly font: FontFacts;
  readonly fill: string | null;
  readonly border: boolean;
  readonly sides: BorderFacts;
  readonly align: AlignFacts;
  readonly protection: { readonly locked: boolean; readonly hidden: boolean };
  /** The cellStyleXfs entry it derives from. */
  readonly xfId: number;
  /**
   * Whether its font colour and its fill are its own: written in another form than its cell style's. Excel draws a
   * table style's font colour and fill only where they are not: a fill D9E1F2 with the Normal theme 1 font
   * shows the style's white font; rgb FF000000 or auto in its place shows black.
   */
  readonly own: { readonly color: boolean; readonly fill: boolean };
}
export interface StylesRead {
  readonly numFmts: ReadonlyMap<number, string>;
  readonly xfs: readonly XfFacts[];
  /** The named cell styles by their cellStyleXfs index. */
  readonly styleNames: ReadonlyMap<number, string>;
  readonly cellStyles: readonly string[];
  readonly dxfs: number;
  /** The theme's colours by Excel's index, lt1 first; [] when the workbook has no theme part. */
  readonly theme: readonly (string | null)[];
}

export const DEFAULT_FONT: FontFacts = {
  bold: false,
  italic: false,
  underline: null,
  strike: false,
  color: null,
  size: 11,
  name: "Calibri",
};
const DEFAULT_ALIGN: AlignFacts = {
  horizontal: null,
  vertical: null,
  indent: 0,
  rotation: 0,
  wrap: false,
};

function list(t: XmlTokens, parent: string, child: string): number[] {
  const p = kid(t, t.root, parent);
  return p === undefined ? [] : kids(t, p, child);
}

/** A flag element such as <b/> is on unless its val says otherwise. */
function flag(t: XmlTokens, font: number, name: string): boolean {
  const e = kid(t, font, name);
  return e !== undefined && bool(attr(t, e, "val"), true);
}

function fontOf(t: XmlTokens, f: number, palette: Palette): FontFacts {
  const u = kid(t, f, "u");
  const sz = kid(t, f, "sz");
  const name = kid(t, f, "name");
  return {
    bold: flag(t, f, "b"),
    italic: flag(t, f, "i"),
    underline: u === undefined ? null : (attr(t, u, "val") ?? "single"),
    strike: flag(t, f, "strike"),
    color: colorOf(t, kid(t, f, "color"), palette),
    size: (sz === undefined ? null : num(attr(t, sz, "val"))) ?? DEFAULT_FONT.size,
    name: (name === undefined ? undefined : attr(t, name, "val")) ?? DEFAULT_FONT.name,
  };
}

/** The colour of a solid pattern fill; any other fill draws no single colour over the cell. */
function fillOf(t: XmlTokens, f: number, palette: Palette): string | null {
  const p = kid(t, f, "patternFill");
  if (p === undefined || attr(t, p, "patternType") !== "solid") return null;
  return colorOf(t, kid(t, p, "fgColor"), palette) ?? colorOf(t, kid(t, p, "bgColor"), palette);
}

function borderOf(t: XmlTokens, b: number): boolean {
  return childElements(t, b).some((side) => (attr(t, side, "style") ?? "none") !== "none");
}

export const NO_SIDES: BorderFacts = { left: null, right: null, top: null, bottom: null };

/** The line on each side of a cell that has the border. */
function sidesOf(t: XmlTokens, b: number, palette: Palette): BorderFacts {
  const line = (side: BorderSide): BorderFacts[BorderSide] => {
    const e = kid(t, b, side);
    const style = e === undefined ? "none" : (attr(t, e, "style") ?? "none");
    return e === undefined || style === "none" ? null : { style, color: colorOf(t, kid(t, e, "color"), palette) };
  };
  return { left: line("left"), right: line("right"), top: line("top"), bottom: line("bottom") };
}

function alignOf(t: XmlTokens, xf: number): AlignFacts {
  const a = kid(t, xf, "alignment");
  if (a === undefined) return DEFAULT_ALIGN;
  return {
    horizontal: attr(t, a, "horizontal") ?? null,
    vertical: attr(t, a, "vertical") ?? null,
    indent: int(attr(t, a, "indent")) ?? 0,
    rotation: int(attr(t, a, "textRotation")) ?? 0,
    wrap: bool(attr(t, a, "wrapText"), false),
  };
}

function protectionOf(t: XmlTokens, xf: number): XfFacts["protection"] {
  const p = kid(t, xf, "protection");
  return {
    locked: p === undefined ? true : bool(attr(t, p, "locked"), true),
    hidden: p === undefined ? false : bool(attr(t, p, "hidden"), false),
  };
}

function numFmtsOf(t: XmlTokens): Map<number, string> {
  const out = new Map<number, string>();
  for (const n of list(t, "numFmts", "numFmt")) {
    const id = int(attr(t, n, "numFmtId"));
    const code = attr(t, n, "formatCode");
    if (id !== null && code !== undefined) out.set(id, code);
  }
  return out;
}

function namedStyles(t: XmlTokens): { names: Map<number, string>; all: string[] } {
  const names = new Map<number, string>();
  const all: string[] = [];
  for (const s of list(t, "cellStyles", "cellStyle")) {
    const name = attr(t, s, "name");
    const xfId = int(attr(t, s, "xfId"));
    if (name === undefined) continue;
    all.push(name);
    // builtinId 0 is Normal, which every unstyled cell derives from: it names no class.
    if (xfId !== null && !names.has(xfId) && attr(t, s, "builtinId") !== "0") names.set(xfId, name);
  }
  return { names, all };
}

/** A font's colour element and a fill as written, attributes in name order: two forms are equal when these are. */
function colorForm(t: XmlTokens, font: number): string {
  const c = kid(t, font, "color");
  if (c === undefined) return "";
  return attributesOf(t, c)
    .map((a) => `${a.name}=${a.raw}`)
    .sort()
    .join(" ");
}
function fillForm(t: XmlTokens, fill: number): string {
  const r = elementRange(t, fill);
  return t.source.slice(r.from, r.to).replace(/\s+/gu, " ");
}

/** Each cellXfs entry's own font colour and fill, against the cellStyleXfs entry it derives from. */
function ownOf(t: XmlTokens, xfs: readonly number[]): XfFacts["own"][] {
  const fonts = list(t, "fonts", "font").map((f) => colorForm(t, f));
  const fills = list(t, "fills", "fill").map((f) => fillForm(t, f));
  const ids = (x: number | undefined): [number, number] =>
    x === undefined ? [0, 0] : [int(attr(t, x, "fontId")) ?? 0, int(attr(t, x, "fillId")) ?? 0];
  const styles = list(t, "cellStyleXfs", "xf");
  return xfs.map((x) => {
    const [font, fill] = ids(x);
    const [styleFont, styleFill] = ids(styles[int(attr(t, x, "xfId")) ?? 0]);
    return {
      color: (fonts[font] ?? "") !== (fonts[styleFont] ?? ""),
      fill: (fills[fill] ?? "") !== (fills[styleFill] ?? ""),
    };
  });
}

export function readStyles(t: XmlTokens | null, palette: Palette): StylesRead {
  if (t === null)
    return {
      numFmts: new Map(),
      xfs: [],
      styleNames: new Map(),
      cellStyles: [],
      dxfs: 0,
      theme: palette.theme,
    };
  const numFmts = numFmtsOf(t);
  const fonts = list(t, "fonts", "font").map((f) => fontOf(t, f, palette));
  const fills = list(t, "fills", "fill").map((f) => fillOf(t, f, palette));
  const borders = list(t, "borders", "border").map((b) => ({
    any: borderOf(t, b),
    sides: sidesOf(t, b, palette),
  }));
  const entries = list(t, "cellXfs", "xf");
  const own = ownOf(t, entries);
  const xfs = entries.map((x, k): XfFacts => {
    const numFmtId = int(attr(t, x, "numFmtId")) ?? 0;
    const border = borders[int(attr(t, x, "borderId")) ?? 0];
    return {
      numFmtId,
      code: formatCode(numFmtId, numFmts),
      font: fonts[int(attr(t, x, "fontId")) ?? 0] ?? DEFAULT_FONT,
      fill: fills[int(attr(t, x, "fillId")) ?? 0] ?? null,
      border: border?.any ?? false,
      sides: border?.sides ?? NO_SIDES,
      align: alignOf(t, x),
      protection: protectionOf(t, x),
      xfId: int(attr(t, x, "xfId")) ?? 0,
      own: own[k] ?? { color: false, fill: false },
    };
  });
  const { names, all } = namedStyles(t);
  return {
    numFmts,
    xfs,
    styleNames: names,
    cellStyles: all,
    dxfs: list(t, "dxfs", "dxf").length,
    theme: palette.theme,
  };
}

export interface DxfFacts {
  readonly fill: string | null;
  readonly font: string | null;
  readonly bold: boolean;
}

/** A dxf's fill and font colours, for a conditional format's summary. A dxf's solid fill is its bgColor. */
export function dxfFacts(t: XmlTokens | null, palette: Palette): readonly DxfFacts[] {
  if (t === null) return [];
  return list(t, "dxfs", "dxf").map((d): DxfFacts => {
    const fill = kid(t, d, "fill");
    const p = fill === undefined ? undefined : kid(t, fill, "patternFill");
    const font = kid(t, d, "font");
    const color = (e: number | undefined, name: string): string | null =>
      e === undefined ? null : colorOf(t, kid(t, e, name), palette);
    return {
      fill: color(p, "bgColor") ?? color(p, "fgColor"),
      font: color(font, "color"),
      bold: font !== undefined && flag(t, font, "b"),
    };
  });
}
