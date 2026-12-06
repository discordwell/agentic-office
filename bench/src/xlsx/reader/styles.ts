// Styles resolved to visible facts (ECMA-376 Part 1): each cellXfs entry becomes the font, fill, border and
// alignment a reader sees, and its number format code. Protection, apply flags and the cell-style link are left out,
// so two entries that look the same print the same.
import { elements, type XElement } from "../../reference/xml.ts";
import { at, bool, canon, kid, kids, NS, num, shape } from "./xml.ts";

/** Built-in number formats that ECMA-376 Part 1, 18.8.30 gives a fixed code. The rest depend on the locale. */
const BUILTIN: ReadonlyMap<number, string> = new Map([
  [0, "General"],
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
  [11, "0.00E+00"],
  [12, "# ?/?"],
  [13, "# ??/??"],
  [14, "mm-dd-yy"],
  [15, "d-mmm-yy"],
  [16, "d-mmm"],
  [17, "mmm-yy"],
  [18, "h:mm AM/PM"],
  [19, "h:mm:ss AM/PM"],
  [20, "h:mm"],
  [21, "h:mm:ss"],
  [22, "m/d/yy h:mm"],
  [37, "#,##0 ;(#,##0)"],
  [38, "#,##0 ;[Red](#,##0)"],
  [39, "#,##0.00;(#,##0.00)"],
  [40, "#,##0.00;[Red](#,##0.00)"],
  [45, "mm:ss"],
  [46, "[h]:mm:ss"],
  [47, "mmss.0"],
  [48, "##0.0E+0"],
  [49, "@"],
]);

export function color(el: XElement | undefined): unknown {
  if (el === undefined) return undefined;
  if (bool(at(el, "auto"))) return { auto: true };
  const tint = at(el, "tint");
  const t = tint === undefined ? undefined : num(tint, 0);
  const rgb = at(el, "rgb");
  if (rgb !== undefined) return { rgb: rgb.toUpperCase(), tint: t };
  const theme = at(el, "theme");
  if (theme !== undefined) return { theme: num(theme, 0), tint: t };
  const indexed = at(el, "indexed");
  if (indexed !== undefined) return { indexed: num(indexed, 0), tint: t };
  return undefined;
}

/** `<b/>` is on; `val` of "0" or "false" turns it off (CT_BooleanProperty). */
function flag(el: XElement, local: string): boolean {
  const e = kid(el, NS.main, local);
  return e !== undefined && bool(at(e, "val"), true);
}

/** A font or a run's rPr: what a reader sees of its text. */
export function fontFacts(el: XElement | undefined): Record<string, unknown> | null {
  if (el === undefined) return null;
  const u = kid(el, NS.main, "u");
  const underline = u === undefined ? undefined : (at(u, "val") ?? "single");
  return {
    name: at(kid(el, NS.main, "name") ?? kid(el, NS.main, "rFont"), "val"),
    size: (() => {
      const v = at(kid(el, NS.main, "sz"), "val");
      return v === undefined ? undefined : num(v, 0);
    })(),
    bold: flag(el, "b"),
    italic: flag(el, "i"),
    strike: flag(el, "strike"),
    underline: underline === "none" ? undefined : underline,
    color: color(kid(el, NS.main, "color")),
    vertAlign: at(kid(el, NS.main, "vertAlign"), "val"),
  };
}

function fillFacts(el: XElement | undefined): unknown {
  if (el === undefined) return null;
  const pattern = kid(el, NS.main, "patternFill");
  if (pattern !== undefined) {
    const type = at(pattern, "patternType") ?? "none";
    if (type === "none") return { pattern: "none" };
    return {
      pattern: type,
      fg: color(kid(pattern, NS.main, "fgColor")),
      bg: color(kid(pattern, NS.main, "bgColor")),
    };
  }
  const gradient = kid(el, NS.main, "gradientFill");
  return gradient === undefined ? { pattern: "none" } : { gradient: shape(gradient) };
}

function borderFacts(el: XElement | undefined): unknown {
  if (el === undefined) return null;
  const edge = (local: string): unknown => {
    const e = kid(el, NS.main, local);
    const style = at(e, "style");
    return style === undefined || style === "none"
      ? undefined
      : { style, color: color(kid(e, NS.main, "color")) };
  };
  return {
    left: edge("left") ?? edge("start"),
    right: edge("right") ?? edge("end"),
    top: edge("top"),
    bottom: edge("bottom"),
    diagonal: edge("diagonal"),
    diagonalUp: bool(at(el, "diagonalUp")) || undefined,
    diagonalDown: bool(at(el, "diagonalDown")) || undefined,
  };
}

function alignFacts(el: XElement | undefined): unknown {
  if (el === undefined) return {};
  const n = (local: string): number | undefined => {
    const v = at(el, local);
    return v === undefined || num(v, 0) === 0 ? undefined : num(v, 0);
  };
  const h = at(el, "horizontal");
  const v = at(el, "vertical");
  return {
    horizontal: h === "general" ? undefined : h,
    vertical: v === "bottom" ? undefined : v,
    indent: n("indent"),
    rotation: n("textRotation"),
    wrap: bool(at(el, "wrapText")) || undefined,
    shrink: bool(at(el, "shrinkToFit")) || undefined,
  };
}

export interface StyleTable {
  /** Canonical JSON of each cellXfs entry's visible facts, by index. */
  readonly xfStyles: readonly string[];
  /** Each cellXfs entry's number format code. */
  readonly xfFormats: readonly string[];
  /** Canonical JSON of each dxf, for conditional formats. */
  readonly dxfs: readonly string[];
}

export const EMPTY_STYLES: StyleTable = { xfStyles: [], xfFormats: [], dxfs: [] };

export function readStyles(root: XElement | undefined): StyleTable {
  if (root === undefined) return EMPTY_STYLES;
  const list = (parent: string, child: string): XElement[] => {
    const p = kid(root, NS.main, parent);
    return p === undefined ? [] : kids(p, NS.main, child);
  };
  const codes = new Map<number, string>(BUILTIN);
  for (const f of list("numFmts", "numFmt"))
    codes.set(num(at(f, "numFmtId"), -1), at(f, "formatCode") ?? "");
  const codeOf = (id: number): string => codes.get(id) ?? `builtin:${id}`;
  const fonts = list("fonts", "font");
  const fills = list("fills", "fill");
  const borders = list("borders", "border");
  const xfs = list("cellXfs", "xf");
  const pick = (items: XElement[], id: string | undefined): XElement | undefined =>
    items[num(id, 0)];
  const xfStyles = xfs.map((xf) =>
    canon({
      font: fontFacts(pick(fonts, at(xf, "fontId"))),
      fill: fillFacts(pick(fills, at(xf, "fillId"))),
      border: borderFacts(pick(borders, at(xf, "borderId"))),
      align: alignFacts(kid(xf, NS.main, "alignment")),
    }),
  );
  const xfFormats = xfs.map((xf) => codeOf(num(at(xf, "numFmtId"), 0)));
  const dxfs = list("dxfs", "dxf").map((d) => {
    const nf = kid(d, NS.main, "numFmt");
    return canon({
      font: fontFacts(kid(d, NS.main, "font")),
      fill: fillFacts(kid(d, NS.main, "fill")),
      border: borderFacts(kid(d, NS.main, "border")),
      align: alignFacts(kid(d, NS.main, "alignment")),
      numFmt: nf === undefined ? undefined : (at(nf, "formatCode") ?? ""),
      other: elements(d)
        .filter((e) => !["font", "fill", "border", "alignment", "numFmt"].includes(e.local))
        .map(shape),
    });
  });
  return { xfStyles, xfFormats, dxfs };
}
