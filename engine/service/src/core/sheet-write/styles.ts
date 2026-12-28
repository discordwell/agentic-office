// Append-only styles: a new xf goes at the end of cellXfs, a new number format gets an id of at least 164 and above
// every id in use, a new font, fill or border is appended when a format needs one, and each count moves. No existing entry
// changes, so every cell that shares an xf keeps sharing it. cellStyleXfs is untouched, and dxfs takes the look of a
// new colour rule (rule-dxf.ts). An entry equal to the one a format asks for is reused, so a format applied twice adds
// nothing.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  BORDER_SIDES,
  type BorderLines,
  type FormatProps,
  type LookPart,
  type PartName,
  type RuleLook,
  type XfIndex,
} from "@agentic-office/types";
import { partXml, relationshipsOf, type PartEdit } from "../opc/index.ts";
import { formatCode, type WorkbookModel } from "../sml/index.ts";
import { localName, spliceXml, tagName, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { el, keyOf, withAttr, withKid, writeEl, type El } from "./elements.ts";
import { dxfOf } from "./rule-dxf.ts";
import { appended, listOf, startOf, type List } from "./style-lists.ts";

const FIRST_CUSTOM = 164;
// Built-in ids whose code is the same in every language: 5 to 8, 14 and 22 follow the system's settings.
const FIXED_BUILTINS = [
  0, 1, 2, 3, 4, 9, 10, 11, 12, 13, 15, 16, 17, 18, 19, 20, 21, 37, 38, 39, 40, 45, 46, 47, 48, 49,
];
// CT_Stylesheet's children in order, for a <numFmts> the part lacks.
const AFTER_NUMFMTS = [
  "fonts",
  "fills",
  "borders",
  "cellStyleXfs",
  "cellXfs",
  "cellStyles",
  "dxfs",
];
const FONT_TAIL = ["sz", "color", "name", "family", "charset", "scheme"];
/** The properties a font holds. */
const FONT_PROPS = ["bold", "italic", "color", "size", "underline", "strike", "font"] as const;
/** The horizontal alignments an indent applies to (ECMA-376 Part 1, 18.18.40). */
const INDENTED: readonly string[] = ["left", "right", "distributed"];
/** A font's children in the order the code here writes them, and those each part of a look names. */
const FONT_ORDER = ["b", "i", "strike", "u", ...FONT_TAIL];
const FONT_PARTS: { readonly [P in LookPart]?: readonly string[] } = {
  underline: ["u"],
  strike: ["strike"],
  size: ["sz"],
  font: ["name", "family", "charset", "scheme"],
};

/** A font's children by the property of a look that each is, and an alignment's attributes. */
const FONT_KIDS: Readonly<Record<string, readonly string[]>> = {
  bold: ["b"],
  italic: ["i"],
  underline: ["u"],
  strike: ["strike"],
  color: ["color"],
  size: ["sz"],
  name: ["name", "family", "charset", "scheme"],
};
const ALIGN_ATTRS: Readonly<Record<string, string>> = { horizontal: "horizontal", vertical: "vertical", indent: "indent", rotation: "textRotation", wrap: "wrapText" };

/** "#1F4E79" or "1f4e79" as ARGB, or null when it is not six hex digits. */
export function argbOf(color: string): string | null {
  const m = /^#?([0-9A-Fa-f]{6})$/u.exec(color.trim());
  return m === null ? null : `FF${(m[1] ?? "").toUpperCase()}`;
}

export class StyleWriter {
  private readonly part: PartName | null;
  private readonly tokens: XmlTokens | null;
  private readonly xfs: List;
  private readonly styleXfs: List;
  private readonly fonts: List;
  private readonly fills: List;
  private readonly borders: List;
  private readonly dxfs: List;
  private readonly numFmts: Map<number, string>;
  private readonly addedFmts: [number, string][] = [];

  constructor(doc: OpenDocument, model: WorkbookModel) {
    const rel = relationshipsOf(doc, model.part).find((r) => r.type.endsWith("/styles"));
    this.part = rel?.part ?? null;
    const read = this.part === null ? undefined : partXml(doc, this.part);
    this.tokens = read?.ok === true ? read.xml.tokens : null;
    const t = this.tokens;
    const empty = (): List => ({ container: null, items: [], base: 0, keys: new Map() });
    this.xfs = t === null ? empty() : listOf(t, "cellXfs", "xf");
    this.styleXfs = t === null ? empty() : listOf(t, "cellStyleXfs", "xf");
    this.fonts = t === null ? empty() : listOf(t, "fonts", "font");
    this.fills = t === null ? empty() : listOf(t, "fills", "fill");
    this.borders = t === null ? empty() : listOf(t, "borders", "border");
    this.dxfs = t === null ? empty() : listOf(t, "dxfs", "dxf");
    this.numFmts = new Map(model.styles.numFmts);
  }

  /** Whether the workbook has a styles part a format can add to. */
  get writable(): boolean {
    return this.tokens !== null && this.xfs.container !== null;
  }

  /** The id of a number format code: a fixed built-in, one the file has, or a new one. */
  numFmtId(code: string): number {
    for (const id of FIXED_BUILTINS) if (formatCode(id, new Map()) === code) return id;
    for (const [id, c] of this.numFmts) if (c === code) return id;
    const id = Math.max(FIRST_CUSTOM - 1, ...this.numFmts.keys()) + 1;
    this.numFmts.set(id, code);
    this.addedFmts.push([id, code]);
    return id;
  }

  private index(list: List, entry: El): number {
    const key = keyOf(entry);
    const had = list.keys.get(key);
    if (had !== undefined) return had;
    const at = list.items.push(entry) - 1;
    list.keys.set(key, at);
    return at;
  }

  private fontWith(id: number, props: FormatProps): number {
    let f = this.fonts.items[id] ?? el("font");
    const flag = (name: string, on: boolean | undefined, before: readonly string[]): void => {
      if (on !== undefined) f = withKid(f, name, on ? el(name) : null, before);
    };
    flag("b", props.bold, ["i", "strike", "u", ...FONT_TAIL]);
    flag("i", props.italic, ["strike", "u", ...FONT_TAIL]);
    flag("strike", props.strike, ["u", ...FONT_TAIL]);
    flag("u", props.underline, FONT_TAIL);
    if (props.color !== undefined) {
      const argb = props.color === null ? null : argbOf(props.color);
      f = withKid(
        f,
        "color",
        argb === null ? null : el("color", { rgb: argb }),
        FONT_TAIL.slice(2),
      );
    }
    if (props.size !== undefined)
      f = withKid(f, "sz", el("sz", { val: String(props.size) }), FONT_TAIL.slice(1));
    // A theme's font goes by the theme's name for it, which another font drops, and its family and script with it.
    if (props.font !== undefined) {
      f = withKid(f, "name", el("name", { val: props.font }), FONT_TAIL.slice(FONT_TAIL.indexOf("name") + 1));
      for (const kin of ["family", "charset", "scheme"]) f = withKid(f, kin, null);
    }
    return this.index(this.fonts, f);
  }

  private fillWith(fill: string | null): number {
    const argb = fill === null ? null : argbOf(fill);
    if (argb === null) return 0;
    const pattern = el("patternFill", { patternType: "solid" }, [
      el("fgColor", { rgb: argb }),
      el("bgColor", { indexed: "64" }),
    ]);
    return this.index(this.fills, el("fill", {}, [pattern]));
  }

  /** A thin line on each edge in the automatic colour: index 64, the system foreground (ECMA-376 Part 1, 18.8.27). */
  private thinBorder(): number {
    const edge = (side: string): El =>
      el(side, { style: "thin" }, [el("color", { indexed: "64" })]);
    const sides = ["left", "right", "top", "bottom"].map(edge);
    return this.index(this.borders, el("border", {}, [...sides, el("diagonal")]));
  }

  /** Border `id` with the lines of the sides `lines` names, each set or taken off; an automatic colour is index 64. */
  private linesOn(id: number, lines: BorderLines): number {
    let b = this.borders.items[id] ?? el("border");
    for (const [k, side] of BORDER_SIDES.entries()) {
      const line = lines[side];
      if (line === undefined) continue;
      const color = line === null || line.color === null ? null : argbOf(line.color);
      const drawn =
        line === null
          ? el(side)
          : el(side, { style: line.weight }, [
              el("color", color === null ? { indexed: "64" } : { rgb: color }),
            ]);
      b = withKid(b, side, drawn, [...BORDER_SIDES.slice(k + 1), "diagonal", "vertical", "horizontal"]);
    }
    return this.index(this.borders, b);
  }

  /** No line on any edge, as the workbook's first border is by Excel's convention; one is appended where it is not. */
  private noBorder(): number {
    const sides = ["left", "right", "top", "bottom", "diagonal"].map((side) => el(side));
    return this.index(this.borders, el("border", {}, sides));
  }

  private aligned(x: El, props: FormatProps): El {
    if ([props.align, props.wrap, props.indent, props.vertical, props.rotate].every((v) => v === undefined)) return x;
    let a = x.kids.find((k) => k.name === "alignment") ?? el("alignment");
    if (props.align !== undefined) a = withAttr(a, "horizontal", props.align);
    if (props.wrap !== undefined) a = withAttr(a, "wrapText", props.wrap ? "1" : null);
    if (props.vertical !== undefined) a = withAttr(a, "vertical", props.vertical === "bottom" ? null : props.vertical);
    // ECMA-376 Part 1, 18.8.1: 0 to 90 turns the text up, and 91 to 180 turns it down by 90 less.
    if (props.rotate !== undefined)
      a = withAttr(a, "textRotation", props.rotate === 0 ? null : String(props.rotate > 0 ? props.rotate : 90 - props.rotate));
    if (props.indent !== undefined) {
      a = withAttr(a, "indent", props.indent > 0 ? String(props.indent) : null);
      // An indent is from a side: text aligned to neither is aligned left with it, as Excel's Increase Indent does.
      if (props.indent > 0 && !INDENTED.includes(a.attrs.get("horizontal") ?? ""))
        a = withAttr(a, "horizontal", "left");
    }
    const next = withKid(x, "alignment", a.attrs.size === 0 ? null : a, ["protection", "extLst"]);
    return withAttr(next, "applyAlignment", "1");
  }

  /** The index of a colour rule's look among the workbook's dxfs: one it has, or a new one. */
  dxf(look: RuleLook): number {
    return this.index(this.dxfs, dxfOf(look));
  }

  /** The xf equal to `from` with these properties changed: an existing one, or a new one appended. */
  withProps(from: XfIndex, props: FormatProps): XfIndex {
    let x =
      this.xfs.items[from] ??
      this.xfs.items[0] ??
      el("xf", { numFmtId: "0", fontId: "0", fillId: "0", borderId: "0", xfId: "0" });
    const set = (attr: string, apply: string, value: number): void => {
      x = withAttr(withAttr(x, attr, String(value)), apply, "1");
    };
    if (props.numberFormat !== undefined)
      set("numFmtId", "applyNumberFormat", this.numFmtId(props.numberFormat));
    if (FONT_PROPS.some((k) => props[k] !== undefined))
      set("fontId", "applyFont", this.fontWith(Number(x.attrs.get("fontId") ?? "0"), props));
    if (props.fill !== undefined) set("fillId", "applyFill", this.fillWith(props.fill));
    const { border } = props;
    if (typeof border === "boolean")
      set("borderId", "applyBorder", border ? this.thinBorder() : this.noBorder());
    else if (border !== undefined)
      set("borderId", "applyBorder", this.linesOn(Number(x.attrs.get("borderId") ?? "0"), border));
    x = this.aligned(x, props);
    return this.index(this.xfs, x) as XfIndex;
  }

  /**
   * The xf that looks as `xf` of another workbook does: its font, fill, border, number format, alignment and
   * protection, each an entry this one has or a new one. `inked` writes a colour as this workbook reads it, where the
   * two have other themes.
   */
  imported(from: StyleWriter, xf: XfIndex, inked: (color: El) => El): XfIndex {
    const x = from.xfs.items[xf] ?? from.xfs.items[0];
    if (x === undefined || !this.writable) return 0 as XfIndex;
    const own = (e: El): El => (/[cC]olor$/u.test(e.name) ? inked(e) : { ...e, kids: e.kids.map(own) });
    const entry = (theirs: List, list: List, attr: string, none: string): string => {
      const e = theirs.items[Number(x.attrs.get(attr) ?? "0")];
      return String(this.index(list, e === undefined ? el(none) : own(e)));
    };
    const id = Number(x.attrs.get("numFmtId") ?? "0");
    const made = el(
      "xf",
      {
        numFmtId: String(this.numFmtId(formatCode(id, from.numFmts))),
        fontId: entry(from.fonts, this.fonts, "fontId", "font"),
        fillId: entry(from.fills, this.fills, "fillId", "fill"),
        borderId: entry(from.borders, this.borders, "borderId", "border"),
        xfId: "0",
        applyNumberFormat: "1",
        applyFont: "1",
        applyFill: "1",
        applyBorder: "1",
      },
      x.kids.filter((k) => k.name === "alignment" || k.name === "protection"),
    );
    const kid = (e: El, name: string, apply: string): El => (e.kids.some((k) => k.name === name) ? withAttr(e, apply, "1") : e);
    return this.index(this.xfs, kid(kid(made, "alignment", "applyAlignment"), "protection", "applyProtection")) as XfIndex;
  }

  /** The index of a colour rule's look of another workbook among this one's dxfs: one it has, or a new one. */
  importedDxf(from: StyleWriter, at: number, inked: (color: El) => El): number | null {
    const own = (e: El): El => (/[cC]olor$/u.test(e.name) ? inked(e) : { ...e, kids: e.kids.map(own) });
    const e = from.dxfs.items[at];
    return e === undefined ? null : this.index(this.dxfs, own(e));
  }

  /** The xf equal to `cell` with these properties of `xf` of another workbook, by their names in book-pairs' LookParts. */
  importedParts(cell: XfIndex, from: StyleWriter, xf: XfIndex, parts: readonly string[], inked: (color: El) => El): XfIndex {
    const theirs = from.xfs.items[xf] ?? from.xfs.items[0];
    let x = this.xfs.items[cell] ?? this.xfs.items[0];
    if (theirs === undefined || x === undefined) return cell;
    const own = (e: El): El => (/[cC]olor$/u.test(e.name) ? inked(e) : { ...e, kids: e.kids.map(own) });
    const entry = (list: List, of: El, attr: string, none: string): El => list.items[Number(of.attrs.get(attr) ?? "0")] ?? el(none);
    const set = (attr: string, apply: string, value: number): void => {
      x = withAttr(withAttr(x as El, attr, String(value)), apply, "1");
    };
    /** `mine` with the children of `its` that `names` tells, each in its place among `order`. */
    const taken = (mine: El, its: El, names: readonly string[], order: readonly string[]): El =>
      names.reduce((e, name) => { const kid = its.kids.find((k) => k.name === name); return withKid(e, name, kid === undefined ? null : own(kid), order.slice(order.indexOf(name) + 1)); }, mine);
    if (parts.includes("number")) set("numFmtId", "applyNumberFormat", this.numFmtId(formatCode(Number(theirs.attrs.get("numFmtId") ?? "0"), from.numFmts)));
    const font = parts.flatMap((p) => FONT_KIDS[p] ?? []);
    if (font.length > 0) set("fontId", "applyFont", this.index(this.fonts, taken(entry(this.fonts, x, "fontId", "font"), entry(from.fonts, theirs, "fontId", "font"), font, FONT_ORDER)));
    if (parts.includes("fill")) set("fillId", "applyFill", this.index(this.fills, own(entry(from.fills, theirs, "fillId", "fill"))));
    const sides = BORDER_SIDES.filter((s) => parts.includes(s));
    if (sides.length > 0) set("borderId", "applyBorder", this.index(this.borders, taken(entry(this.borders, x, "borderId", "border"), entry(from.borders, theirs, "borderId", "border"), sides, [...BORDER_SIDES, "diagonal", "vertical", "horizontal"])));
    const placed = parts.flatMap((p) => (Object.hasOwn(ALIGN_ATTRS, p) ? [ALIGN_ATTRS[p] ?? p] : []));
    if (placed.length > 0) {
      const its = theirs.kids.find((k) => k.name === "alignment");
      const a = placed.reduce((e, name) => withAttr(e, name, its?.attrs.get(name) ?? null), x.kids.find((k) => k.name === "alignment") ?? el("alignment"));
      x = withAttr(withKid(x, "alignment", a.attrs.size === 0 ? null : a, ["protection", "extLst"]), "applyAlignment", "1");
    }
    if (parts.includes("locked")) x = withAttr(withKid(x, "protection", theirs.kids.find((k) => k.name === "protection") ?? null, ["extLst"]), "applyProtection", "1");
    return this.index(this.xfs, x) as XfIndex;
  }

  /** The xf equal to `look` with the number format of `cell`. */
  withNumberOf(look: XfIndex, cell: XfIndex): XfIndex {
    const x = this.xfs.items[look];
    const c = this.xfs.items[cell] ?? this.xfs.items[0];
    if (x === undefined || c === undefined) return look;
    const id = withAttr(x, "numFmtId", c.attrs.get("numFmtId") ?? "0");
    const next = withAttr(id, "applyNumberFormat", c.attrs.get("applyNumberFormat") ?? null);
    return this.index(this.xfs, next) as XfIndex;
  }

  /**
   * The xf equal to `cell` with these parts of `look`: its border, its font's underline, strike, size or name, its
   * indent or its horizontal alignment. All else of the cell's look stays: its number format, fill, bold, colour, wrap.
   */
  withPartsOf(cell: XfIndex, look: XfIndex, parts: readonly LookPart[]): XfIndex {
    const from = this.xfs.items[look];
    let x = this.xfs.items[cell] ?? this.xfs.items[0];
    if (from === undefined || x === undefined) return cell;
    if (parts.includes("border"))
      x = withAttr(
        withAttr(x, "borderId", from.attrs.get("borderId") ?? "0"),
        "applyBorder",
        from.attrs.get("applyBorder") ?? null,
      );
    const kids = parts.flatMap((p) => FONT_PARTS[p] ?? []);
    if (kids.length > 0) {
      const theirs = this.fonts.items[Number(from.attrs.get("fontId") ?? "0")] ?? el("font");
      let f = this.fonts.items[Number(x.attrs.get("fontId") ?? "0")] ?? el("font");
      for (const name of kids)
        f = withKid(
          f,
          name,
          theirs.kids.find((k) => k.name === name) ?? null,
          FONT_ORDER.slice(FONT_ORDER.indexOf(name) + 1),
        );
      x = withAttr(withAttr(x, "fontId", String(this.index(this.fonts, f))), "applyFont", "1");
    }
    const attrs = [
      ...(parts.includes("indent") ? ["horizontal", "indent"] : []),
      ...(parts.includes("align") ? ["horizontal"] : []),
    ];
    if (attrs.length > 0) {
      const theirs = from.kids.find((k) => k.name === "alignment");
      let a = x.kids.find((k) => k.name === "alignment") ?? el("alignment");
      for (const name of new Set(attrs)) a = withAttr(a, name, theirs?.attrs.get(name) ?? null);
      x = withKid(x, "alignment", a.attrs.size === 0 ? null : a, ["protection", "extLst"]);
      x = withAttr(x, "applyAlignment", "1");
    }
    return this.index(this.xfs, x) as XfIndex;
  }

  /** The xf equal to `look` with the fill and border of `frame`, or with one of the two. */
  withFrameOf(look: XfIndex, frame: XfIndex, parts: readonly ("fill" | "border")[] = ["fill", "border"]): XfIndex {
    const x = this.xfs.items[look];
    const f = this.xfs.items[frame];
    if (x === undefined || f === undefined) return frame;
    let next = x;
    for (const part of parts) {
      const [attr, apply] = part === "fill" ? ["fillId", "applyFill"] : ["borderId", "applyBorder"];
      next = withAttr(
        withAttr(next, attr, f.attrs.get(attr) ?? "0"),
        apply,
        f.attrs.get(apply) ?? null,
      );
    }
    return this.index(this.xfs, next) as XfIndex;
  }

  /**
   * The xf equal to `from` with `ink` as a font colour of its own, where its font's colour element is its cell
   * style's: Excel draws a table style's font colour over such a cell's, so its own fill would show the style's font.
   */
  withOwnInk(from: XfIndex, ink: string): XfIndex {
    const x = this.xfs.items[from] ?? this.xfs.items[0];
    if (x === undefined) return from;
    const style = this.styleXfs.items[Number(x.attrs.get("xfId") ?? "0")];
    const colour = (font: string | undefined): string => {
      const c = this.fonts.items[Number(font ?? "0")]?.kids.find((k) => k.name === "color");
      return c === undefined ? "" : keyOf(c);
    };
    return colour(x.attrs.get("fontId")) === colour(style?.attrs.get("fontId"))
      ? this.withProps(from, { color: ink })
      : from;
  }

  /**
   * The colour of `from`'s solid fill where its fill is its own, not its cell style's: six hex digits, or null for
   * none or a fill of no rgb colour. For an entry appended here; the model reads the file's own.
   */
  ownFill(from: XfIndex): string | null {
    const x = this.xfs.items[from];
    if (x === undefined) return null;
    const style = this.styleXfs.items[Number(x.attrs.get("xfId") ?? "0")];
    const id = x.attrs.get("fillId") ?? "0";
    if (id === (style?.attrs.get("fillId") ?? "0")) return null;
    const pattern = this.fills.items[Number(id)]?.kids.find((k) => k.name === "patternFill");
    const rgb = pattern?.kids.find((k) => k.name === "fgColor")?.attrs.get("rgb");
    const solid = pattern?.attrs.get("patternType") === "solid";
    return rgb === undefined || !solid ? null : rgb.slice(-6);
  }

  /** The styles part with every appended entry and moved count, or null when nothing was appended. */
  edit(): PartEdit | null {
    const t = this.tokens;
    const grew = [this.xfs, this.fonts, this.fills, this.borders, this.dxfs].some(
      (l) => l.items.length > l.base,
    );
    if (t === null || this.part === null || (!grew && this.addedFmts.length === 0)) return null;
    const name = tagName(t, t.root);
    const p = name.slice(0, name.length - localName(name).length);
    const splices: XmlSplice[] = [];
    for (const l of [this.fonts, this.fills, this.borders, this.xfs])
      splices.push(...appended(t, l, p));
    splices.push(...this.formats(t, p), ...this.looks(t, p));
    return { part: this.part, text: spliceXml(t.source, splices) };
  }

  /** The dxfs appended, in a <dxfs> of their own, before what CT_Stylesheet has after it, where the part has none. */
  private looks(t: XmlTokens, p: string): XmlSplice[] {
    const all = this.dxfs.items;
    if (this.dxfs.container !== null || all.length === 0) return appended(t, this.dxfs, p);
    const at = startOf(t, ["tableStyles", "colors", "extLst"]);
    const text = `<${p}dxfs count="${all.length}">${all.map((e) => writeEl(e, p)).join("")}</${p}dxfs>`;
    return [{ from: at, to: at, text }];
  }

  private formats(t: XmlTokens, p: string): XmlSplice[] {
    if (this.addedFmts.length === 0) return [];
    const added = this.addedFmts.map(([id, code]) =>
      el("numFmt", { numFmtId: String(id), formatCode: code }),
    );
    const list = listOf(t, "numFmts", "numFmt");
    if (list.container !== null)
      return appended(t, { ...list, items: [...list.items, ...added] }, p);
    const at = startOf(t, AFTER_NUMFMTS);
    const text = `<${p}numFmts count="${added.length}">${added.map((e) => writeEl(e, p)).join("")}</${p}numFmts>`;
    return [{ from: at, to: at, text }];
  }
}
